import { colToName, rangesIntersect } from '../engine/address';
import { CondEvaluator } from '../engine/condformat';
import type { FormulaRef } from '../engine/formula';
import { mergeAt } from '../engine/sheetMeta';
import {
  DEFAULT_FONT,
  DEFAULT_FONT_SIZE,
  MAX_COLS,
  MAX_ROWS,
  cellKey,
  type BorderSide,
  type CellStyle,
  type Range,
} from '../engine/types';
import type { Workbook } from '../engine/workbook';
import type { Layout, Quadrant } from './layout';
import { borderColor, GRID_THEMES, textColor, type GridTheme } from '../ui/theme';
import { fontStack } from '../ui/fonts';

export const REF_COLORS = ['#1a73e8', '#d93025', '#188038', '#9334e6', '#e37400', '#12b5cb', '#b31412', '#c5221f'];


export interface Overlay {
  refs: FormulaRef[];
  fillPreview: Range | null;
  pointRange: Range | null;
  resizeGuide: { axis: 'col' | 'row'; pos: number } | null;
}

export function fontFor(style: CellStyle, zoom: number): string {
  const px = ((style.fontSize ?? DEFAULT_FONT_SIZE) * 96) / 72 * zoom;
  const family = style.fontFamily ?? DEFAULT_FONT;
  return `${style.italic ? 'italic ' : ''}${style.bold ? 'bold ' : ''}${px.toFixed(2)}px ${fontStack(family)}`;
}

const wrapCache = new Map<string, string[]>();

export function wrapLines(ctx: CanvasRenderingContext2D, text: string, width: number): string[] {
  const key = `${ctx.font}|${width}|${text}`;
  const cached = wrapCache.get(key);
  if (cached) return cached;
  const out: string[] = [];
  for (const para of text.split('\n')) {
    const words = para.split(/(\s+)/);
    let line = '';
    for (const w of words) {
      const test = line + w;
      if (line && ctx.measureText(test).width > width) {
        out.push(line.trimEnd());
        line = w.trimStart();
        while (ctx.measureText(line).width > width && line.length > 1) {
          let cut = line.length - 1;
          while (cut > 1 && ctx.measureText(line.slice(0, cut)).width > width) cut--;
          out.push(line.slice(0, cut));
          line = line.slice(cut);
        }
      } else line = test;
    }
    out.push(line);
  }
  if (wrapCache.size > 5000) wrapCache.clear();
  wrapCache.set(key, out);
  return out;
}

/** Formato General de Excel en columnas angostas: menos decimales y, si no alcanza, notación científica. */
export function fitGeneral(v: number, maxW: number, measure: (s: string) => number): string | null {
  const abs = Math.abs(v);
  const candidates: string[] = [];
  if (abs < 1e11 && (abs >= 1e-4 || v === 0)) {
    for (let d = 9; d >= 0; d--) {
      const s = String(Number(v.toFixed(d)));
      if (!s.includes('e') && candidates[candidates.length - 1] !== s && !(s === '0' && v !== 0)) candidates.push(s);
    }
  }
  for (let m = 5; m >= 0; m--) {
    const [mant, exp] = v.toExponential(m).split('e');
    const e = Number(exp);
    candidates.push(`${String(Number(mant))}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`);
  }
  return candidates.find((s) => measure(s) <= maxW) ?? null;
}

function lineWidth(b: BorderSide): number {
  return b.style === 'thick' ? 3 : b.style === 'medium' ? 2 : 1;
}

function strokeBorder(ctx: CanvasRenderingContext2D, t: GridTheme, b: BorderSide, x1: number, y1: number, x2: number, y2: number) {
  ctx.save();
  ctx.strokeStyle = borderColor(t, b.color);
  const w = lineWidth(b);
  ctx.lineWidth = w;
  if (b.style === 'dashed') ctx.setLineDash([4, 2]);
  if (b.style === 'dotted') ctx.setLineDash([1, 2]);
  const odd = w % 2 === 1 ? 0.5 : 0;
  ctx.beginPath();
  if (b.style === 'double') {
    const vertical = x1 === x2;
    for (const off of [-1, 1]) {
      ctx.moveTo((vertical ? x1 + off : x1) + odd, (vertical ? y1 : y1 + off) + odd);
      ctx.lineTo((vertical ? x2 + off : x2) + odd, (vertical ? y2 : y2 + off) + odd);
    }
  } else {
    ctx.moveTo(x1 + odd, y1 + odd);
    ctx.lineTo(x2 + odd, y2 + odd);
  }
  ctx.stroke();
  ctx.restore();
}

export class Renderer {
  private cond: CondEvaluator;
  private t: GridTheme = GRID_THEMES.light;

  constructor(readonly wb: Workbook) {
    this.cond = new CondEvaluator(wb);
  }

  draw(ctx: CanvasRenderingContext2D, L: Layout, ov: Overlay, theme: GridTheme = GRID_THEMES.light) {
    this.t = theme;
    const t = theme;
    ctx.save();
    ctx.fillStyle = t.bg;
    ctx.fillRect(0, 0, L.viewW, L.viewH);
    for (const q of L.quadrants()) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(q.x, q.y, q.w, q.h);
      ctx.clip();
      this.drawCells(ctx, L, q);
      this.drawOverlay(ctx, L, q, ov);
      ctx.restore();
    }
    this.drawHeaders(ctx, L);
    if (L.freezeCols > 0) {
      ctx.fillStyle = t.freezeLine;
      ctx.fillRect(L.headerW + L.frozenW - 1, 0, 2, L.viewH);
    }
    if (L.freezeRows > 0) {
      ctx.fillStyle = t.freezeLine;
      ctx.fillRect(0, L.headerH + L.frozenH - 1, L.viewW, 2);
    }
    if (ov.resizeGuide) {
      ctx.fillStyle = t.accent;
      if (ov.resizeGuide.axis === 'col') ctx.fillRect(ov.resizeGuide.pos - 1, 0, 2, L.viewH);
      else ctx.fillRect(0, ov.resizeGuide.pos - 1, L.viewW, 2);
    }
    ctx.restore();
  }

  private drawCells(ctx: CanvasRenderingContext2D, L: Layout, q: Quadrant) {
    const wb = this.wb;
    const meta = wb.meta;
    const sheet = wb.active;
    const qx = (c: number) => L.headerW + L.cols.offsetOf(c) - q.scrollX;
    const qy = (r: number) => L.headerH + L.rows.offsetOf(r) - q.scrollY;
    const used = wb.usedSize();

    if (meta.showGrid) {
      ctx.fillStyle = this.t.grid;
      const top = qy(q.r0);
      const bottom = qy(q.r1 + 1);
      const left = qx(q.c0);
      const right = qx(q.c1 + 1);
      for (let c = q.c0; c <= q.c1; c++) {
        if (L.cols.sizeOf(c) > 0) ctx.fillRect(qx(c + 1) - 1, top, 1, bottom - top);
      }
      for (let r = q.r0; r <= q.r1; r++) {
        if (L.rows.sizeOf(r) > 0) ctx.fillRect(left, qy(r + 1) - 1, right - left, 1);
      }
    }

    const visible: Range = { r1: q.r0, c1: q.c0, r2: q.r1, c2: q.c1 };
    const merges = meta.merges.filter((m) => rangesIntersect(m, visible));
    const covered = new Set<number>();
    for (const m of merges) {
      for (let r = Math.max(m.r1, q.r0); r <= Math.min(m.r2, q.r1); r++) {
        for (let c = Math.max(m.c1, q.c0); c <= Math.min(m.c2, q.c1); c++) covered.add(cellKey(r, c));
      }
    }

    const hasLineStyles = meta.colStyles.size > 0 || meta.rowStyles.size > 0;
    const borders: Array<() => void> = [];

    for (let r = q.r0; r <= q.r1; r++) {
      if (L.rows.sizeOf(r) === 0) continue;
      const y = qy(r);
      const h = qy(r + 1) - y;
      for (let c = q.c0; c <= q.c1; c++) {
        if (L.cols.sizeOf(c) === 0) continue;
        if (covered.size && covered.has(cellKey(r, c))) continue;
        const inData = r < used.rows && c < used.cols;
        const hasStyle = hasLineStyles || meta.styles.has(cellKey(r, c));
        if (!inData && !hasStyle) continue;
        const x = qx(c);
        const w = qx(c + 1) - x;
        this.drawCell(ctx, L, sheet, r, c, x, y, w, h, inData, q, qx, borders);
      }
    }
    for (const m of merges) {
      const x = qx(m.c1);
      const y = qy(m.r1);
      const w = qx(m.c2 + 1) - x;
      const h = qy(m.r2 + 1) - y;
      ctx.fillStyle = this.t.bg;
      ctx.fillRect(x, y, w - 1, h - 1);
      this.drawCell(ctx, L, sheet, m.r1, m.c1, x, y, w, h, m.r1 < used.rows && m.c1 < used.cols, q, qx, borders, true);
    }
    for (const b of borders) b();
  }

  private drawCell(
    ctx: CanvasRenderingContext2D,
    L: Layout,
    sheet: number,
    r: number,
    c: number,
    x: number,
    y: number,
    w: number,
    h: number,
    inData: boolean,
    q: Quadrant,
    qx: (c: number) => number,
    borders: Array<() => void>,
    merged = false,
  ) {
    const wb = this.wb;
    const style = wb.styleAt(r, c);
    const display = inData ? wb.getDisplay(r, c) : { text: '', kind: 'empty' as const };
    const cond = display.kind !== 'empty' ? this.cond.styleFor(sheet, r, c, wb.getValue(r, c), display.text) : null;
    const fill = cond?.fill ?? style.fill;
    if (fill) {
      ctx.fillStyle = fill;
      ctx.fillRect(x, y, w - 1, h - 1);
    }
    if (display.text) {
      const st = cond?.bold ? { ...style, bold: true } : style;
      ctx.font = fontFor(st, L.zoom);
      ctx.fillStyle = textColor(this.t, cond?.color ?? style.color, fill);
      const pad = 3 * L.zoom;
      const defaultAlign = display.kind === 'number' ? 'right' : display.kind === 'bool' || display.kind === 'error' ? 'center' : 'left';
      const align = style.hAlign ?? defaultAlign;
      const fontPx = ((style.fontSize ?? DEFAULT_FONT_SIZE) * 96) / 72 * L.zoom;
      let text = display.text;
      let clipX = x;
      let clipW = w - 1;
      if (style.wrap) {
        const lines = wrapLines(ctx, text, Math.max(4, w - pad * 2));
        const lh = fontPx * 1.2;
        const total = lines.length * lh;
        let ty = style.vAlign === 'top' ? y + 2 : style.vAlign === 'middle' ? y + (h - total) / 2 : y + h - total - 2;
        ctx.save();
        ctx.beginPath();
        ctx.rect(x, y, w - 1, h - 1);
        ctx.clip();
        ctx.textBaseline = 'top';
        for (const line of lines) {
          this.drawTextLine(ctx, line, align, x, w, pad, ty + (lh - fontPx) / 2, fontPx, style, 'top');
          ty += lh;
        }
        ctx.restore();
      } else {
        const tw = ctx.measureText(text).width;
        if (display.kind === 'number' && tw > w - pad * 2 && !merged) {
          const value = wb.getValue(r, c);
          const general = (!style.numFmt || style.numFmt === 'General') && /^-?[\d.]+(E[+-]\d+)?$/.test(text);
          const fitted = general && typeof value === 'number' ? fitGeneral(value, w - pad * 2, (s) => ctx.measureText(s).width) : null;
          if (fitted) text = fitted;
          else {
            const hashW = ctx.measureText('#').width;
            text = '#'.repeat(Math.max(1, Math.floor((w - pad * 2) / hashW)));
          }
        } else if (tw > w - pad * 2 && align === 'left' && display.kind === 'text' && !merged) {
          let cc = c + 1;
          let extra = 0;
          const limit = Math.min(q.c1, c + 50);
          while (cc <= limit && wb.isEmpty(r, cc) && !mergeAt(wb.meta, r, cc) && extra < tw) {
            extra += qx(cc + 1) - qx(cc);
            cc++;
          }
          clipW += extra;
        } else if (tw > w - pad * 2 && align === 'right' && display.kind === 'text' && !merged) {
          let cc = c - 1;
          let extra = 0;
          while (cc >= Math.max(q.c0, c - 50) && wb.isEmpty(r, cc) && extra < tw) {
            extra += qx(cc + 1) - qx(cc);
            cc--;
          }
          clipX -= extra;
          clipW += extra;
        }
        ctx.save();
        ctx.beginPath();
        ctx.rect(clipX, y, clipW, h - 1);
        ctx.clip();
        const valign = style.vAlign ?? 'bottom';
        let ty: number;
        if (valign === 'top') {
          ctx.textBaseline = 'top';
          ty = y + 2;
        } else if (valign === 'middle') {
          ctx.textBaseline = 'middle';
          ty = y + h / 2;
        } else {
          ctx.textBaseline = 'alphabetic';
          ty = y + h - Math.max(4, fontPx * 0.28);
        }
        const firstLine = text.includes('\n') ? text.split('\n')[0] : text;
        this.drawTextLine(ctx, firstLine, align, x, w, pad, ty, fontPx, style, ctx.textBaseline);
        ctx.restore();
      }
    }
    const b = style.border;
    if (b) {
      const t = this.t;
      borders.push(() => {
        if (b.top) strokeBorder(ctx, t, b.top, x - 1, y - 1, x + w - 1, y - 1);
        if (b.bottom) strokeBorder(ctx, t, b.bottom, x - 1, y + h - 1, x + w - 1, y + h - 1);
        if (b.left) strokeBorder(ctx, t, b.left, x - 1, y - 1, x - 1, y + h - 1);
        if (b.right) strokeBorder(ctx, t, b.right, x + w - 1, y - 1, x + w - 1, y + h - 1);
      });
    }
  }

  private drawTextLine(
    ctx: CanvasRenderingContext2D,
    text: string,
    align: 'left' | 'center' | 'right',
    x: number,
    w: number,
    pad: number,
    ty: number,
    fontPx: number,
    style: CellStyle,
    baseline: CanvasTextBaseline,
  ) {
    ctx.textAlign = align;
    const tx = align === 'left' ? x + pad : align === 'right' ? x + w - pad - 1 : x + w / 2;
    ctx.fillText(text, tx, ty);
    if (style.underline || style.strike) {
      const tw = ctx.measureText(text).width;
      const left = align === 'left' ? tx : align === 'right' ? tx - tw : tx - tw / 2;
      const base = baseline === 'top' ? ty + fontPx * 0.85 : baseline === 'middle' ? ty + fontPx * 0.35 : ty;
      const lw = Math.max(1, fontPx / 14);
      if (style.underline) ctx.fillRect(left, base + lw, tw, lw);
      if (style.strike) ctx.fillRect(left, base - fontPx * 0.3, tw, lw);
    }
  }

  private drawOverlay(ctx: CanvasRenderingContext2D, L: Layout, q: Quadrant, ov: Overlay) {
    const wb = this.wb;
    const qx = (c: number) => L.headerW + L.cols.offsetOf(Math.min(c, MAX_COLS)) - q.scrollX;
    const qy = (r: number) => L.headerH + L.rows.offsetOf(Math.min(r, MAX_ROWS)) - q.scrollY;
    const rect = (r: Range) => ({ x: qx(r.c1), y: qy(r.r1), w: qx(r.c2 + 1) - qx(r.c1), h: qy(r.r2 + 1) - qy(r.r1) });

    ov.refs.forEach((ref, i) => {
      if (ref.sheet && ref.sheet.toLowerCase() !== wb.meta.name.toLowerCase()) return;
      const color = REF_COLORS[i % REF_COLORS.length];
      const R = rect(ref.range);
      ctx.fillStyle = `${color}1f`;
      ctx.fillRect(R.x, R.y, R.w - 1, R.h - 1);
      ctx.strokeStyle = color;
      ctx.lineWidth = 2;
      ctx.setLineDash(ov.pointRange ? [4, 3] : []);
      ctx.strokeRect(R.x, R.y, R.w - 1, R.h - 1);
      ctx.setLineDash([]);
    });

    const sel = wb.selection;
    const r = sel.range;
    const R = rect(r);
    const a = mergeAt(wb.meta, sel.active.row, sel.active.col) ?? { r1: sel.active.row, c1: sel.active.col, r2: sel.active.row, c2: sel.active.col };
    const A = rect(a);
    const t = this.t;
    ctx.fillStyle = t.selFill;
    const multi = r.r1 !== a.r1 || r.r2 !== a.r2 || r.c1 !== a.c1 || r.c2 !== a.c2;
    if (multi) {
      ctx.fillRect(R.x, R.y, R.w, A.y - R.y);
      ctx.fillRect(R.x, A.y + A.h, R.w, R.y + R.h - (A.y + A.h));
      ctx.fillRect(R.x, A.y, A.x - R.x, A.h);
      ctx.fillRect(A.x + A.w, A.y, R.x + R.w - (A.x + A.w), A.h);
    }
    ctx.strokeStyle = t.accent;
    ctx.lineWidth = 2;
    ctx.strokeRect(R.x, R.y, R.w - 1, R.h - 1);
    if (multi) {
      ctx.lineWidth = 1;
      ctx.strokeRect(A.x + 1.5, A.y + 1.5, A.w - 4, A.h - 4);
    }
    if (!wb.edit && r.r2 < MAX_ROWS - 1 && r.c2 < MAX_COLS - 1) {
      ctx.fillStyle = t.bg;
      ctx.fillRect(R.x + R.w - 5, R.y + R.h - 5, 8, 8);
      ctx.fillStyle = t.accent;
      ctx.fillRect(R.x + R.w - 4, R.y + R.h - 4, 6, 6);
    }

    const cb = wb.clipboard;
    if (cb && cb.hfSheet === wb.meta.hfId) {
      const C = rect(cb.range);
      ctx.strokeStyle = t.accent;
      ctx.lineWidth = 2;
      ctx.setLineDash([5, 3]);
      ctx.strokeRect(C.x, C.y, C.w - 1, C.h - 1);
      ctx.setLineDash([]);
    }
    if (ov.fillPreview) {
      const F = rect(ov.fillPreview);
      ctx.strokeStyle = t.fillPreview;
      ctx.lineWidth = 1;
      ctx.setLineDash([3, 3]);
      ctx.strokeRect(F.x + 0.5, F.y + 0.5, F.w - 2, F.h - 2);
      ctx.setLineDash([]);
    }
  }

  private drawHeaders(ctx: CanvasRenderingContext2D, L: Layout) {
    const wb = this.wb;
    const t = this.t;
    const sel = wb.selection.range;
    const fullCols = sel.r1 === 0 && sel.r2 === MAX_ROWS - 1;
    const fullRows = sel.c1 === 0 && sel.c2 === MAX_COLS - 1;
    const fontPx = Math.round(12 * Math.max(0.8, L.zoom));
    ctx.font = `${fontPx}px "Segoe UI", system-ui, sans-serif`;
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'center';

    const quads = L.quadrants();
    const colBands = new Map<string, Quadrant>();
    const rowBands = new Map<string, Quadrant>();
    for (const q of quads) {
      colBands.set(`${q.x}`, q);
      rowBands.set(`${q.y}`, q);
    }

    ctx.fillStyle = t.headerBg;
    ctx.fillRect(0, 0, L.viewW, L.headerH);
    ctx.fillRect(0, 0, L.headerW, L.viewH);

    for (const q of colBands.values()) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(q.x, 0, q.w, L.headerH);
      ctx.clip();
      for (let c = q.c0; c <= q.c1; c++) {
        if (L.cols.sizeOf(c) === 0) continue;
        const x = L.headerW + L.cols.offsetOf(c) - q.scrollX;
        const w = L.cols.sizeOf(c);
        const inSel = c >= sel.c1 && c <= sel.c2;
        if (inSel) {
          ctx.fillStyle = fullCols ? t.headerFullBg : t.headerSelBg;
          ctx.fillRect(x, 0, w, L.headerH);
        }
        ctx.fillStyle = t.headerLine;
        ctx.fillRect(x + w - 1, 0, 1, L.headerH);
        ctx.fillStyle = inSel && fullCols ? t.headerFullText : inSel ? t.headerSelText : t.headerText;
        if (w > 8) ctx.fillText(colToName(c), x + w / 2, L.headerH / 2 + 1);
      }
      if (sel.c1 <= q.c1 && sel.c2 >= q.c0) {
        ctx.fillStyle = t.accent;
        const x1 = L.headerW + L.cols.offsetOf(Math.max(sel.c1, q.c0)) - q.scrollX;
        const x2 = L.headerW + L.cols.offsetOf(Math.min(sel.c2, q.c1) + 1) - q.scrollX;
        ctx.fillRect(x1, L.headerH - 2, x2 - x1, 2);
      }
      ctx.restore();
    }
    for (const q of rowBands.values()) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(0, q.y, L.headerW, q.h);
      ctx.clip();
      for (let r = q.r0; r <= q.r1; r++) {
        if (L.rows.sizeOf(r) === 0) continue;
        const y = L.headerH + L.rows.offsetOf(r) - q.scrollY;
        const h = L.rows.sizeOf(r);
        const inSel = r >= sel.r1 && r <= sel.r2;
        if (inSel) {
          ctx.fillStyle = fullRows ? t.headerFullBg : t.headerSelBg;
          ctx.fillRect(0, y, L.headerW, h);
        }
        ctx.fillStyle = t.headerLine;
        ctx.fillRect(0, y + h - 1, L.headerW, 1);
        ctx.fillStyle = inSel && fullRows ? t.headerFullText : inSel ? t.headerSelText : t.headerText;
        if (h > 8) ctx.fillText(String(r + 1), L.headerW / 2, y + h / 2 + 1);
      }
      if (sel.r1 <= q.r1 && sel.r2 >= q.r0) {
        ctx.fillStyle = t.accent;
        const y1 = L.headerH + L.rows.offsetOf(Math.max(sel.r1, q.r0)) - q.scrollY;
        const y2 = L.headerH + L.rows.offsetOf(Math.min(sel.r2, q.r1) + 1) - q.scrollY;
        ctx.fillRect(L.headerW - 2, y1, 2, y2 - y1);
      }
      ctx.restore();
    }
    ctx.fillStyle = t.headerLine;
    ctx.fillRect(0, L.headerH - 1, L.viewW, 1);
    ctx.fillRect(L.headerW - 1, 0, 1, L.viewH);
    ctx.fillStyle = t.headerBg;
    ctx.fillRect(0, 0, L.headerW - 1, L.headerH - 1);
    ctx.fillStyle = t.headerLine;
    ctx.beginPath();
    ctx.moveTo(L.headerW - 5, L.headerH - 5);
    ctx.lineTo(L.headerW - 5, L.headerH - 14);
    ctx.lineTo(L.headerW - 14, L.headerH - 5);
    ctx.fill();
  }
}
