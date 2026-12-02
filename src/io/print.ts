import { CondEvaluator } from '../engine/condformat';
import { isRowHidden, mergeAt } from '../engine/sheetMeta';
import { DEFAULT_COL_WIDTH, DEFAULT_FONT, DEFAULT_FONT_SIZE, DEFAULT_ROW_HEIGHT, type BorderSide } from '../engine/types';
import type { Workbook } from '../engine/workbook';
import { fontStack } from '../ui/fonts';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function borderCss(b: BorderSide | undefined): string | undefined {
  if (!b) return undefined;
  const w = b.style === 'thick' ? 3 : b.style === 'medium' ? 2 : b.style === 'double' ? 3 : 1;
  const style = b.style === 'dashed' ? 'dashed' : b.style === 'dotted' ? 'dotted' : b.style === 'double' ? 'double' : 'solid';
  return `${w}px ${style} ${b.color}`;
}

function sheetHtml(wb: Workbook, index: number, grid: boolean): string {
  const meta = wb.sheets[index];
  const { rows, cols } = wb.usedSize(index);
  if (rows === 0 || cols === 0) return `<h2>${esc(meta.name)}</h2><p class="empty">(hoja vacía)</p>`;
  const cond = new CondEvaluator(wb);
  const colgroup = Array.from({ length: cols }, (_, c) => meta.hiddenCols.has(c) ? '' : `<col style="width:${meta.colWidths.get(c) ?? DEFAULT_COL_WIDTH}px">`).join('');
  const body: string[] = [];
  for (let r = 0; r < rows; r++) {
    if (isRowHidden(meta,r)) continue;
    const tds: string[] = [];
    for (let c = 0; c < cols; c++) {
      if (meta.hiddenCols.has(c)) continue;
      const m = mergeAt(meta, r, c);
      if (m && (m.r1 !== r || m.c1 !== c)) continue;
      const span = m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : '';
      const d = wb.getDisplay(r, c, index);
      const s = wb.styleAt(r, c, index);
      const cs = d.kind !== 'empty' ? cond.styleFor(index, r, c, wb.getValue(r, c, index), d.text) : null;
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
    body.push(`<tr style="height:${meta.rowHeights.get(r) ?? DEFAULT_ROW_HEIGHT}px">${tds.join('')}</tr>`);
  }
  return `<h2>${esc(meta.name)}</h2><table class="${grid && meta.showGrid ? 'grid' : ''}"><colgroup>${colgroup}</colgroup><tbody>${body.join('')}</tbody></table>`;
}

export function buildPrintHtml(wb: Workbook, opts: { allSheets: boolean; grid: boolean; title: string }): string {
  const indexes = opts.allSheets ? wb.sheets.map((_, i) => i) : [wb.active];
  const sections = indexes.map((i) => `<section>${sheetHtml(wb, i, opts.grid)}</section>`).join('');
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
    @page { margin: 12mm; }
    body { font-family: ${fontStack(DEFAULT_FONT)}; font-size: ${DEFAULT_FONT_SIZE}pt; margin: 0; }
    h2 { font-size: 10pt; color: #555; margin: 0 0 4px; }
    section + section { page-break-before: always; }
    table { border-collapse: collapse; table-layout: fixed; }
    td { padding: 1px 4px; overflow: hidden; }
    table.grid td { outline: 0.5px solid #c8c8c8; outline-offset: -0.5px; }
    .empty { color: #888; }
    * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
  </style></head><body>${sections}</body></html>`;
}

/** Imprime mediante un iframe oculto; en el diálogo se puede elegir "Guardar como PDF". */
export function printWorkbook(wb: Workbook, opts: { allSheets: boolean; grid: boolean; title: string }) {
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
