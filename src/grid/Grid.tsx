import { useCallback, useEffect, useImperativeHandle, useLayoutEffect, useMemo, useRef, useState, type Ref } from 'react';
import { cellName, normalizeRange, rangeName } from '../engine/address';
import { canInsertReference, findReferences } from '../engine/formula';
import { mergeAt } from '../engine/sheetMeta';
import { MAX_COLS, MAX_ROWS, type CellPos, type Range } from '../engine/types';
import type { MoveDir, Workbook } from '../engine/workbook';
import { applyAutocomplete, autocompleteState, functionAtCaret, FunctionHint, FunctionList, toggleAbsolute } from '../ui/editing';
import { Layout } from './layout';
import { fontFor, Renderer, type Overlay } from './renderer';
import { textColor, type GridTheme } from '../ui/theme';
import { listOptions, ValidationError } from '../engine/validation';

export interface GridHandle {
  focus(): void;
  autofit(axis: 'col' | 'row', indexes: number[]): void;
}

export interface GridMenuRequest {
  x: number;
  y: number;
  kind: 'cell' | 'col' | 'row';
}

interface Props {
  wb: Workbook;
  version: number;
  zoom: number;
  onZoom: (z: number) => void;
  onMenu: (req: GridMenuRequest) => void;
  /** Atajos globales (Ctrl+S, Ctrl+B…). Devuelve true si se manejaron. */
  onShortcut: (e: KeyboardEvent | React.KeyboardEvent) => boolean;
  onError: (msg: string) => void;
  theme: GridTheme;
  onFilter: (col: number) => void;
  onInvalid: (error: ValidationError) => void;
  ref?: Ref<GridHandle>;
}

type Drag =
  | { kind: 'select'; anchor: CellPos }
  | { kind: 'cols'; anchor: number }
  | { kind: 'rows'; anchor: number }
  | { kind: 'fill'; source: Range; target: Range }
  | { kind: 'resize'; axis: 'col' | 'row'; index: number; start: number; startSize: number; size: number }
  | { kind: 'point'; anchor: CellPos };

const RESIZE_SLOP = 4;

export function Grid({ wb, version, zoom, onZoom, onMenu, onShortcut, onError, theme, onFilter, onInvalid, ref }: Props) {
  const wrapRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const scrollerRef = useRef<HTMLDivElement>(null);
  const editorRef = useRef<HTMLTextAreaElement>(null);
  const rendererRef = useRef<Renderer | null>(null);
  const dragRef = useRef<Drag | null>(null);
  const mouseRef = useRef({ x: 0, y: 0 });
  const pointRef = useRef<{ anchor: CellPos; cursor: CellPos } | null>(null);
  const [view, setView] = useState({ w: 800, h: 600, sx: 0, sy: 0 });
  const [extent, setExtent] = useState({ rows: 200, cols: 40 });
  const [dragTick, setDragTick] = useState(0);
  const [acIndex, setAcIndex] = useState(0);
  const [acDismissed, setAcDismissed] = useState<string | null>(null);
  const [cursor, setCursor] = useState('cell');

  if (!rendererRef.current || rendererRef.current.wb !== wb) rendererRef.current = new Renderer(wb);

  const meta = wb.meta;
  const layout = useMemo(
    () => new Layout(meta, zoom, view.w, view.h, view.sx, view.sy),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [meta, zoom, view, version],
  );
  const layoutRef = useRef(layout);
  layoutRef.current = layout;

  const edit = wb.edit;
  const sel = wb.selection;

  // ---------- Tamaño del área desplazable ----------
  const used = wb.usedSize();
  const needRows = Math.min(MAX_ROWS, Math.max(used.rows + 100, sel.active.row + 100, sel.focus.row < MAX_ROWS - 1 ? sel.focus.row + 100 : 0, extent.rows));
  const needCols = Math.min(MAX_COLS, Math.max(used.cols + 20, sel.active.col + 20, sel.focus.col < MAX_COLS - 1 ? sel.focus.col + 20 : 0, extent.cols));
  const spacerW = layout.headerW + layout.cols.offsetOf(needCols);
  const spacerH = layout.headerH + layout.rows.offsetOf(needRows);

  // ---------- Dibujo ----------
  const overlay = (): Overlay => {
    const d = dragRef.current;
    const refs = edit && edit.text.startsWith('=') ? findReferences(edit.text) : [];
    let resizeGuide: Overlay['resizeGuide'] = null;
    if (d?.kind === 'resize') {
      const L = layoutRef.current;
      resizeGuide =
        d.axis === 'col'
          ? { axis: 'col', pos: L.xOf(d.index) + d.size }
          : { axis: 'row', pos: L.yOf(d.index) + d.size };
    }
    return {
      refs,
      fillPreview: d?.kind === 'fill' ? d.target : null,
      pointRange: pointRef.current ? normalizeRange(pointRef.current.anchor, pointRef.current.cursor) : null,
      resizeGuide,
    };
  };

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const dpr = window.devicePixelRatio || 1;
    const w = Math.max(1, Math.floor(view.w * dpr));
    const h = Math.max(1, Math.floor(view.h * dpr));
    if (canvas.width !== w || canvas.height !== h) {
      canvas.width = w;
      canvas.height = h;
      canvas.style.width = `${view.w}px`;
      canvas.style.height = `${view.h}px`;
    }
    const ctx = canvas.getContext('2d')!;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    rendererRef.current!.draw(ctx, layout, overlay(), theme);
  });

  // ---------- Tamaño del contenedor ----------
  useLayoutEffect(() => {
    const el = scrollerRef.current!;
    const update = () => setView((v) => ({ ...v, w: el.clientWidth, h: el.clientHeight }));
    update();
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  const onScroll = () => {
    const el = scrollerRef.current!;
    setView((v) => ({ ...v, sx: el.scrollLeft, sy: el.scrollTop }));
    if (el.scrollTop + el.clientHeight * 2 > el.scrollHeight) setExtent((e) => ({ ...e, rows: Math.min(MAX_ROWS, needRows + 1000) }));
    if (el.scrollLeft + el.clientWidth * 2 > el.scrollWidth) setExtent((e) => ({ ...e, cols: Math.min(MAX_COLS, needCols + 30) }));
  };

  // Ctrl + rueda = zoom
  useEffect(() => {
    const el = scrollerRef.current!;
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      const next = Math.round(Math.max(0.5, Math.min(2, zoom + (e.deltaY < 0 ? 0.1 : -0.1))) * 10) / 10;
      if (next !== zoom) onZoom(next);
    };
    el.addEventListener('wheel', onWheel, { passive: false });
    return () => el.removeEventListener('wheel', onWheel);
  }, [zoom, onZoom]);

  // ---------- Mantener visible la celda activa ----------
  const lastSel = useRef('');
  useLayoutEffect(() => {
    const key = `${wb.active}|${sel.active.row},${sel.active.col}|${sel.focus.row},${sel.focus.col}`;
    if (key === lastSel.current) return;
    lastSel.current = key;
    const r = sel.range;
    if (r.r1 === 0 && r.r2 === MAX_ROWS - 1 && r.c1 === 0 && r.c2 === MAX_COLS - 1) return;
    const target = dragRef.current ? sel.focus : sel.focus.row !== sel.active.row || sel.focus.col !== sel.active.col ? sel.focus : sel.active;
    const row = r.r1 === 0 && r.r2 === MAX_ROWS - 1 ? layout.rowAt(layout.headerH + layout.frozenH + 1) : target.row;
    const col = r.c1 === 0 && r.c2 === MAX_COLS - 1 ? layout.colAt(layout.headerW + layout.frozenW + 1) : target.col;
    const s = layout.scrollToReveal(row, col);
    const el = scrollerRef.current!;
    if (s.x !== el.scrollLeft || s.y !== el.scrollTop) {
      el.scrollLeft = s.x;
      el.scrollTop = s.y;
      setView((v) => ({ ...v, sx: el.scrollLeft, sy: el.scrollTop }));
    }
  });

  // Al cambiar de hoja se vuelve al principio.
  useLayoutEffect(() => {
    const el = scrollerRef.current!;
    el.scrollLeft = 0;
    el.scrollTop = 0;
    setView((v) => ({ ...v, sx: 0, sy: 0 }));
  }, [wb, wb.active]);

  // ---------- Foco ----------
  const focusEditor = useCallback(() => {
    const ed = editorRef.current;
    if (ed && document.activeElement !== ed) ed.focus({ preventScroll: true });
  }, []);

  useLayoutEffect(() => {
    const active = document.activeElement;
    if (!active || active === document.body || active === editorRef.current) focusEditor();
  }, [wb, focusEditor]);

  // ---------- Autoajuste ----------
  const autofit = useCallback(
    (axis: 'col' | 'row', indexes: number[]) => {
      const ctx = document.createElement('canvas').getContext('2d')!;
      const u = wb.usedSize();
      const sizes = new Map<number, number>();
      for (const i of indexes) {
        let best = 0;
        if (axis === 'col') {
          for (let r = 0; r < Math.min(u.rows, 20000); r++) {
            const d = wb.getDisplay(r, i);
            if (!d.text || mergeAt(wb.meta, r, i)) continue;
            const st = wb.styleAt(r, i);
            ctx.font = fontFor(st, 1);
            const w = Math.max(...d.text.split('\n').map((l) => ctx.measureText(l).width));
            best = Math.max(best, w + 10);
          }
          if (best > 0) sizes.set(i, Math.min(1000, best));
        } else {
          for (let c = 0; c < Math.min(u.cols, 500); c++) {
            const d = wb.getDisplay(i, c);
            if (!d.text) continue;
            const st = wb.styleAt(i, c);
            const px = ((st.fontSize ?? 11) * 96) / 72;
            const lines = st.wrap ? Math.ceil((d.text.length * px * 0.5) / (wb.meta.colWidths.get(c) ?? 90)) : d.text.split('\n').length;
            best = Math.max(best, lines * px * 1.25 + 6);
          }
          sizes.set(i, Math.max(22, best));
        }
      }
      if (!sizes.size) return;
      const values = [...new Set(sizes.values())];
      if (values.length === 1) wb.setSizes(axis, [...sizes.keys()], values[0]);
      else
        wb.transact(axis === 'col' ? 'Autoajustar columnas' : 'Autoajustar filas', () => {
          for (const [i, s] of sizes) wb.setSizes(axis, [i], s);
        });
    },
    [wb],
  );

  useImperativeHandle(ref, () => ({ focus: focusEditor, autofit }), [focusEditor, autofit]);

  // ---------- Señalar referencias en fórmulas ----------
  const pointable = () => {
    const e = wb.edit;
    if (!e) return false;
    if (e.point) return true;
    return canInsertReference(e.text, e.caret);
  };

  const insertPoint = (range: Range) => {
    const e = wb.edit;
    if (!e) return;
    const refText = range.r1 === range.r2 && range.c1 === range.c2 ? cellName(range.r1, range.c1) : rangeName(range);
    const start = e.point ? e.point.start : e.caret;
    const end = e.point ? e.point.end : e.caret;
    const text = e.text.slice(0, start) + refText + e.text.slice(end);
    wb.updateEdit({ text, caret: start + refText.length, point: { start, end: start + refText.length } });
  };

  // ---------- Mouse ----------
  const localPos = (e: { clientX: number; clientY: number }) => {
    const rect = wrapRef.current!.getBoundingClientRect();
    return { x: e.clientX - rect.left, y: e.clientY - rect.top };
  };

  type Hit =
    | { kind: 'corner' }
    | { kind: 'colResize'; index: number }
    | { kind: 'rowResize'; index: number }
    | { kind: 'col'; index: number }
    | { kind: 'row'; index: number }
    | { kind: 'fill' }
    | { kind: 'cell'; row: number; col: number }
    | { kind: 'none' };

  const hitTest = (x: number, y: number): Hit => {
    const L = layoutRef.current;
    if (x >= L.viewW || y >= L.viewH) return { kind: 'none' };
    if (x < L.headerW && y < L.headerH) return { kind: 'corner' };
    if (y < L.headerH) {
      const c = L.colAt(x);
      const right = L.xOf(c + 1, c >= L.freezeCols);
      const left = L.xOf(c, c >= L.freezeCols);
      if (Math.abs(x - right) <= RESIZE_SLOP) return { kind: 'colResize', index: c };
      if (Math.abs(x - left) <= RESIZE_SLOP && c > 0) return { kind: 'colResize', index: c - 1 };
      return { kind: 'col', index: c };
    }
    if (x < L.headerW) {
      const r = L.rowAt(y);
      const bottom = L.yOf(r + 1, r >= L.freezeRows);
      const top = L.yOf(r, r >= L.freezeRows);
      if (Math.abs(y - bottom) <= RESIZE_SLOP) return { kind: 'rowResize', index: r };
      if (Math.abs(y - top) <= RESIZE_SLOP && r > 0) return { kind: 'rowResize', index: r - 1 };
      return { kind: 'row', index: r };
    }
    const s = wb.selection.range;
    if (!wb.edit && s.r2 < MAX_ROWS - 1 && s.c2 < MAX_COLS - 1) {
      const fx = L.xOf(s.c2 + 1, s.c2 >= L.freezeCols);
      const fy = L.yOf(s.r2 + 1, s.r2 >= L.freezeRows);
      if (Math.abs(x - fx) <= 5 && Math.abs(y - fy) <= 5) return { kind: 'fill' };
    }
    return { kind: 'cell', row: L.rowAt(y), col: L.colAt(x) };
  };

  const updateDrag = () => {
    const d = dragRef.current;
    if (!d) return;
    const L = layoutRef.current;
    const { x, y } = mouseRef.current;
    const cell = L.cellAtClamped(x, y);
    switch (d.kind) {
      case 'select':
        wb.selectCell(cell.row, cell.col, true);
        if (d.anchor.row !== wb.selection.active.row || d.anchor.col !== wb.selection.active.col) {
          wb.selectRange(normalizeRange(d.anchor, cell), d.anchor);
        }
        break;
      case 'cols':
        wb.selectRange({ r1: 0, r2: MAX_ROWS - 1, c1: Math.min(d.anchor, cell.col), c2: Math.max(d.anchor, cell.col) }, { row: L.rowAt(L.headerH + L.frozenH + 1), col: d.anchor });
        break;
      case 'rows':
        wb.selectRange({ c1: 0, c2: MAX_COLS - 1, r1: Math.min(d.anchor, cell.row), r2: Math.max(d.anchor, cell.row) }, { row: d.anchor, col: L.colAt(L.headerW + L.frozenW + 1) });
        break;
      case 'fill': {
        const s = d.source;
        const dr = cell.row > s.r2 ? cell.row - s.r2 : cell.row < s.r1 ? cell.row - s.r1 : 0;
        const dc = cell.col > s.c2 ? cell.col - s.c2 : cell.col < s.c1 ? cell.col - s.c1 : 0;
        let t = s;
        if (Math.abs(dr) >= Math.abs(dc) && dr !== 0) t = dr > 0 ? { ...s, r2: cell.row } : { ...s, r1: cell.row };
        else if (dc !== 0) t = dc > 0 ? { ...s, c2: cell.col } : { ...s, c1: cell.col };
        d.target = t;
        setDragTick((n) => n + 1);
        break;
      }
      case 'resize': {
        const pos = d.axis === 'col' ? x : y;
        d.size = Math.max(4, d.startSize + pos - d.start);
        setDragTick((n) => n + 1);
        break;
      }
      case 'point':
        pointRef.current = { anchor: d.anchor, cursor: cell };
        insertPoint(normalizeRange(d.anchor, cell));
        break;
    }
  };

  // Desplazamiento automático al arrastrar fuera de la vista.
  useEffect(() => {
    const id = window.setInterval(() => {
      const d = dragRef.current;
      if (!d || d.kind === 'resize') return;
      const el = scrollerRef.current!;
      const L = layoutRef.current;
      const { x, y } = mouseRef.current;
      let dx = 0;
      let dy = 0;
      if (x > L.viewW - 10) dx = Math.min(60, x - L.viewW + 10);
      else if (x < L.headerW + L.frozenW && d.kind !== 'rows' && el.scrollLeft > 0) dx = -Math.min(60, L.headerW + L.frozenW - x);
      if (y > L.viewH - 10) dy = Math.min(60, y - L.viewH + 10);
      else if (y < L.headerH + L.frozenH && d.kind !== 'cols' && el.scrollTop > 0) dy = -Math.min(60, L.headerH + L.frozenH - y);
      if (dx || dy) {
        el.scrollLeft += dx;
        el.scrollTop += dy;
        updateDrag();
      }
    }, 50);
    return () => window.clearInterval(id);
  });

  useEffect(() => {
    const move = (e: MouseEvent) => {
      if (!dragRef.current) return;
      mouseRef.current = localPos(e);
      updateDrag();
    };
    const up = () => {
      const d = dragRef.current;
      if (!d) return;
      dragRef.current = null;
      try {
        if (d.kind === 'fill') wb.fill(d.source, d.target);
        if (d.kind === 'resize') {
          const s = wb.selection.range;
          const full = d.axis === 'col' ? s.r1 === 0 && s.r2 === MAX_ROWS - 1 : s.c1 === 0 && s.c2 === MAX_COLS - 1;
          const inSel = d.axis === 'col' ? d.index >= s.c1 && d.index <= s.c2 : d.index >= s.r1 && d.index <= s.r2;
          const idx: number[] = [];
          if (full && inSel) for (let i = d.axis === 'col' ? s.c1 : s.r1; i <= (d.axis === 'col' ? s.c2 : s.r2); i++) idx.push(i);
          else idx.push(d.index);
          wb.setSizes(d.axis, idx, d.size / zoom);
        }
      } catch (err) {
        onError((err as Error).message);
      }
      setDragTick((n) => n + 1);
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    return () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
    };
  });

  const onMouseDown = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    const { x, y } = localPos(e);
    mouseRef.current = { x, y };
    const hit = hitTest(x, y);
    const L = layoutRef.current;
    const editingBar = wb.edit?.origin === 'bar';
    e.preventDefault();

    if (hit.kind === 'cell' && wb.edit && wb.edit.text.startsWith('=') && pointable()) {
      const cell = { row: hit.row, col: hit.col };
      if (e.shiftKey && pointRef.current) {
        pointRef.current = { anchor: pointRef.current.anchor, cursor: cell };
        insertPoint(normalizeRange(pointRef.current.anchor, cell));
      } else {
        pointRef.current = { anchor: cell, cursor: cell };
        insertPoint(normalizeRange(cell, cell));
      }
      dragRef.current = { kind: 'point', anchor: pointRef.current.anchor };
      if (!editingBar) focusEditor();
      return;
    }
    if (wb.edit) {
      try { wb.commitEdit('none'); } catch (err) {
        if (err instanceof ValidationError) onInvalid(err);
        else onError((err as Error).message);
        return;
      }
      pointRef.current = null;
    }
    focusEditor();
    switch (hit.kind) {
      case 'corner':
        wb.selectAll();
        break;
      case 'colResize':
        dragRef.current = { kind: 'resize', axis: 'col', index: hit.index, start: x, startSize: L.cols.sizeOf(hit.index), size: L.cols.sizeOf(hit.index) };
        break;
      case 'rowResize':
        dragRef.current = { kind: 'resize', axis: 'row', index: hit.index, start: y, startSize: L.rows.sizeOf(hit.index), size: L.rows.sizeOf(hit.index) };
        break;
      case 'col': {
        const anchor = e.shiftKey ? wb.selection.active.col : hit.index;
        dragRef.current = { kind: 'cols', anchor };
        updateDrag();
        break;
      }
      case 'row': {
        const anchor = e.shiftKey ? wb.selection.active.row : hit.index;
        dragRef.current = { kind: 'rows', anchor };
        updateDrag();
        break;
      }
      case 'fill': {
        const r = wb.clampToUsed(wb.selection.range, true);
        dragRef.current = { kind: 'fill', source: r, target: r };
        break;
      }
      case 'cell':
        if (e.shiftKey) {
          wb.selectCell(hit.row, hit.col, true);
          dragRef.current = { kind: 'select', anchor: wb.selection.active };
        } else {
          wb.selectCell(hit.row, hit.col);
          dragRef.current = { kind: 'select', anchor: wb.selection.active };
        }
        break;
    }
    setDragTick((n) => n + 1);
  };

  const onDoubleClick = (e: React.MouseEvent) => {
    const { x, y } = localPos(e);
    const hit = hitTest(x, y);
    if (hit.kind === 'colResize' || hit.kind === 'rowResize') {
      dragRef.current = null;
      const s = wb.selection.range;
      const axis = hit.kind === 'colResize' ? 'col' : 'row';
      const full = axis === 'col' ? s.r1 === 0 && s.r2 === MAX_ROWS - 1 : s.c1 === 0 && s.c2 === MAX_COLS - 1;
      const idx: number[] = [];
      const [a, b] = axis === 'col' ? [s.c1, s.c2] : [s.r1, s.r2];
      if (full && hit.index >= a && hit.index <= b) for (let i = a; i <= Math.min(b, a + 500); i++) idx.push(i);
      else idx.push(hit.index);
      autofit(axis, idx);
      return;
    }
    if (hit.kind === 'fill') {
      // Doble clic en el controlador: rellenar hacia abajo hasta donde haya datos a la izquierda.
      const s = wb.selection.range;
      const u = wb.usedSize();
      const ref = s.c1 > 0 ? s.c1 - 1 : s.c2 + 1;
      let end = s.r2;
      while (end + 1 < u.rows && !wb.isEmpty(end + 1, ref)) end++;
      if (end > s.r2) wb.fill(s, { ...s, r2: end });
      return;
    }
    if (hit.kind === 'cell') {
      wb.beginEdit({ mode: 'edit' });
      focusEditor();
    }
  };

  const onMouseMoveHover = (e: React.MouseEvent) => {
    if (dragRef.current) return;
    const { x, y } = localPos(e);
    const hit = hitTest(x, y);
    const c =
      hit.kind === 'colResize' ? 'col-resize' : hit.kind === 'rowResize' ? 'row-resize' : hit.kind === 'fill' ? 'crosshair' : hit.kind === 'col' ? 'col-select' : hit.kind === 'row' ? 'row-select' : 'cell';
    if (c !== cursor) setCursor(c);
  };

  const onContextMenu = (e: React.MouseEvent) => {
    e.preventDefault();
    const { x, y } = localPos(e);
    const hit = hitTest(x, y);
    if (wb.edit) {
      try { wb.commitEdit('none'); } catch (err) {
        if (err instanceof ValidationError) onInvalid(err);
        else onError((err as Error).message);
        return;
      }
    }
    const s = wb.selection.range;
    if (hit.kind === 'col') {
      if (!(s.r1 === 0 && s.r2 === MAX_ROWS - 1 && hit.index >= s.c1 && hit.index <= s.c2)) {
        dragRef.current = { kind: 'cols', anchor: hit.index };
        mouseRef.current = { x, y };
        updateDrag();
        dragRef.current = null;
      }
      onMenu({ x: e.clientX, y: e.clientY, kind: 'col' });
    } else if (hit.kind === 'row') {
      if (!(s.c1 === 0 && s.c2 === MAX_COLS - 1 && hit.index >= s.r1 && hit.index <= s.r2)) {
        dragRef.current = { kind: 'rows', anchor: hit.index };
        mouseRef.current = { x, y };
        updateDrag();
        dragRef.current = null;
      }
      onMenu({ x: e.clientX, y: e.clientY, kind: 'row' });
    } else if (hit.kind === 'cell' || hit.kind === 'fill') {
      if (hit.kind === 'cell' && !(hit.row >= s.r1 && hit.row <= s.r2 && hit.col >= s.c1 && hit.col <= s.c2)) wb.selectCell(hit.row, hit.col);
      onMenu({ x: e.clientX, y: e.clientY, kind: 'cell' });
    }
    focusEditor();
  };

  // ---------- Teclado ----------
  const visibleRows = () => {
    const L = layoutRef.current;
    return Math.max(1, Math.floor((L.viewH - L.headerH - L.frozenH) / L.rows.defaultSize) - 1);
  };

  const ac = edit && edit.origin === 'cell' && edit.text.startsWith('=') ? autocompleteState(edit.text, edit.caret) : null;
  const acVisible = ac && acDismissed !== `${edit?.text}|${edit?.caret}`;

  const pickAutocomplete = (name: string) => {
    const e = wb.edit;
    if (!e || !ac) return;
    const r = applyAutocomplete(e.text, e.caret, ac.start, name);
    wb.updateEdit({ text: r.text, caret: r.caret, point: null });
    setAcIndex(0);
  };

  const commit = (dir: MoveDir, fill = false) => {
    try {
      wb.commitEdit(dir, fill);
    } catch (err) {
      if (err instanceof ValidationError) onInvalid(err);
      else { onError((err as Error).message); wb.cancelEdit(); }
      return false;
    }
    pointRef.current = null;
    return true;
  };

  const movePoint = (dRow: number, dCol: number, extend: boolean) => {
    const p = pointRef.current ?? { anchor: wb.selection.active, cursor: wb.selection.active };
    const next = {
      row: Math.max(0, Math.min(MAX_ROWS - 1, p.cursor.row + dRow)),
      col: Math.max(0, Math.min(MAX_COLS - 1, p.cursor.col + dCol)),
    };
    pointRef.current = extend ? { anchor: p.anchor, cursor: next } : { anchor: next, cursor: next };
    insertPoint(normalizeRange(pointRef.current.anchor, pointRef.current.cursor));
    const s = layoutRef.current.scrollToReveal(next.row, next.col);
    const el = scrollerRef.current!;
    el.scrollLeft = s.x;
    el.scrollTop = s.y;
  };

  const onKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.nativeEvent.isComposing) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const ed = wb.edit;

    if (ed && ed.origin === 'cell') {
      if (acVisible && ac) {
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          e.preventDefault();
          setAcIndex((i) => (i + (e.key === 'ArrowDown' ? 1 : -1) + ac.items.length) % ac.items.length);
          return;
        }
        if (e.key === 'Tab' || (e.key === 'Enter' && !ctrl && !e.altKey && !e.shiftKey)) {
          e.preventDefault();
          pickAutocomplete(ac.items[Math.min(acIndex, ac.items.length - 1)]);
          return;
        }
        if (e.key === 'Escape') {
          e.preventDefault();
          setAcDismissed(`${ed.text}|${ed.caret}`);
          return;
        }
      }
      switch (e.key) {
        case 'Enter':
          e.preventDefault();
          if (e.altKey) {
            const t = e.currentTarget;
            const s = t.selectionStart;
            const text = ed.text.slice(0, s) + '\n' + ed.text.slice(t.selectionEnd);
            wb.updateEdit({ text, caret: s + 1, point: null });
            return;
          }
          commit(e.shiftKey ? 'up' : 'down', ctrl);
          return;
        case 'Tab':
          e.preventDefault();
          commit(e.shiftKey ? 'left' : 'right');
          return;
        case 'Escape':
          e.preventDefault();
          wb.cancelEdit();
          pointRef.current = null;
          return;
        case 'F2':
          e.preventDefault();
          wb.updateEdit({ mode: ed.mode === 'enter' ? 'edit' : 'enter', point: null });
          return;
        case 'F4': {
          e.preventDefault();
          const r = toggleAbsolute(ed.text, e.currentTarget.selectionStart);
          if (r) wb.updateEdit({ text: r.text, caret: r.caret, point: null });
          return;
        }
        case 'ArrowUp':
        case 'ArrowDown':
        case 'ArrowLeft':
        case 'ArrowRight': {
          if (ed.mode !== 'enter') return;
          const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key]!;
          e.preventDefault();
          if (ed.text.startsWith('=') && pointable()) {
            movePoint(d[0], d[1], e.shiftKey);
            return;
          }
          if (!commit('none')) return;
          wb.move(d[0], d[1]);
          return;
        }
      }
      return;
    }

    if (onShortcut(e)) {
      e.preventDefault();
      return;
    }

    const nav: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (nav[e.key]) {
      e.preventDefault();
      const [dr, dc] = nav[e.key];
      if (ctrl) wb.jump(dr, dc, e.shiftKey);
      else wb.move(dr, dc, e.shiftKey);
      return;
    }
    switch (e.key) {
      case 'Enter':
        e.preventDefault();
        wb.moveWithinSelection(e.shiftKey ? 'up' : 'down');
        return;
      case 'Tab':
        e.preventDefault();
        wb.moveWithinSelection(e.shiftKey ? 'left' : 'right');
        return;
      case 'F2':
        e.preventDefault();
        wb.beginEdit({ mode: 'edit' });
        return;
      case 'Delete':
        e.preventDefault();
        wb.clearContents();
        return;
      case 'Backspace':
        e.preventDefault();
        wb.beginEdit({ text: '', mode: 'enter' });
        return;
      case 'Escape':
        wb.clearClipboardMark();
        return;
      case 'PageDown':
      case 'PageUp': {
        e.preventDefault();
        const n = visibleRows() * (e.key === 'PageDown' ? 1 : -1);
        wb.move(n, 0, e.shiftKey);
        return;
      }
      case 'Home':
        e.preventDefault();
        if (ctrl) wb.selectCell(0, 0, e.shiftKey);
        else wb.selectCell(wb.selection.active.row, 0, e.shiftKey);
        return;
      case 'End':
        if (ctrl) {
          e.preventDefault();
          const u = wb.usedSize();
          wb.selectCell(Math.max(0, u.rows - 1), Math.max(0, u.cols - 1), e.shiftKey);
        }
        return;
      case ' ':
        if (ctrl || e.shiftKey) {
          e.preventDefault();
          const a = wb.selection.active;
          if (ctrl) wb.selectRange({ r1: 0, r2: MAX_ROWS - 1, c1: wb.selection.range.c1, c2: wb.selection.range.c2 }, a);
          else wb.selectRange({ c1: 0, c2: MAX_COLS - 1, r1: wb.selection.range.r1, r2: wb.selection.range.r2 }, a);
        }
        return;
    }
    if (ctrl) {
      const k = e.key.toLowerCase();
      if (k === 'a') {
        e.preventDefault();
        wb.selectAll();
      } else if (k === 'd') {
        e.preventDefault();
        wb.fillDown();
      } else if (k === 'r') {
        e.preventDefault();
        wb.fillRight();
      } else if (k === 'z' || k === 'y') {
        e.preventDefault();
      }
    }
  };

  const onEditorChange = (e: React.ChangeEvent<HTMLTextAreaElement>) => {
    const t = e.currentTarget;
    if (!wb.edit) {
      // Un Enter que cerró un diálogo puede llegar acá como salto de línea suelto.
      if (t.value.trim() === '') {
        t.value = '';
        return;
      }
      wb.beginEdit({ text: t.value, mode: 'enter', caret: t.selectionStart });
      return;
    }
    pointRef.current = null;
    wb.updateEdit({ text: t.value, caret: t.selectionStart, point: null });
    setAcIndex(0);
  };

  const syncCaret = (e: React.SyntheticEvent<HTMLTextAreaElement>) => {
    const ed = wb.edit;
    const s = e.currentTarget.selectionStart;
    if (ed && ed.caret !== s && ed.text === e.currentTarget.value) wb.updateEdit({ caret: s, point: ed.point && s === ed.point.end ? ed.point : null });
  };

  const onCompositionStart = () => {
    if (!wb.edit) wb.beginEdit({ text: '', mode: 'enter' });
  };

  // Portapapeles
  const onCopy = (e: React.ClipboardEvent, cut = false) => {
    if (wb.edit) return;
    e.preventDefault();
    try {
      const { text, html } = wb.copy(cut);
      e.clipboardData.setData('text/plain', text);
      e.clipboardData.setData('text/html', html);
    } catch (err) {
      onError((err as Error).message);
    }
  };
  const onPaste = (e: React.ClipboardEvent) => {
    if (wb.edit) return;
    e.preventDefault();
    const text = e.clipboardData.getData('text/plain');
    if (!text) return;
    try {
      wb.paste(text);
    } catch (err) {
      onError((err as Error).message);
    }
  };

  // Mantener el cursor del editor sincronizado con el estado.
  useLayoutEffect(() => {
    const ed = editorRef.current;
    if (!ed) return;
    if (!edit) {
      if (ed.value !== '') ed.value = '';
      return;
    }
    if (ed.value !== edit.text) ed.value = edit.text;
    if (document.activeElement === ed && (ed.selectionStart !== edit.caret || ed.selectionEnd !== edit.caret) && ed.value === edit.text) {
      ed.setSelectionRange(edit.caret, edit.caret);
    }
    if (edit.origin === 'cell') focusEditor();
  }, [edit, focusEditor]);

  useEffect(() => {
    if (!edit) pointRef.current = null;
  }, [edit]);

  // ---------- Posición y tamaño del editor ----------
  const activeRange = mergeAt(meta, sel.active.row, sel.active.col) ?? { r1: sel.active.row, c1: sel.active.col, r2: sel.active.row, c2: sel.active.col };
  const editRow = edit ? edit.row : sel.active.row;
  const editCol = edit ? edit.col : sel.active.col;
  const editRange = edit ? (mergeAt(meta, editRow, editCol) ?? { r1: editRow, c1: editCol, r2: editRow, c2: editCol }) : activeRange;
  const er = layout.rectOf(editRange.r1, editRange.c1, editRange.r2, editRange.c2);
  const editStyle = wb.styleAt(editRange.r1, editRange.c1);
  let edW = er.w;
  let edH = er.h;
  if (edit) {
    const ctx = document.createElement('canvas').getContext('2d')!;
    ctx.font = fontFor(editStyle, zoom);
    const lines = edit.text.split('\n');
    const fontPx = ((editStyle.fontSize ?? 11) * 96) / 72 * zoom;
    if (!editStyle.wrap) {
      const tw = Math.max(...lines.map((l) => ctx.measureText(l).width)) + 14 * zoom;
      edW = Math.max(er.w, Math.min(tw, Math.max(er.w, layout.viewW - er.x - 4)));
    }
    edH = Math.max(er.h, lines.length * fontPx * 1.25 + 6);
  }
  const showEditor = !!edit;
  const hint = edit && edit.text.startsWith('=') && !acVisible ? functionAtCaret(edit.text, edit.caret) : null;
  const validation = wb.validationAt(sel.active.row, sel.active.col);
  const dropdownOptions = !edit && validation?.type === 'list' && validation.showDropdown ? listOptions(wb,validation) : [];

  void dragTick;

  return (
    <div className="grid-wrap" ref={wrapRef}>
      <canvas ref={canvasRef} className="grid-canvas" />
      <div
        ref={scrollerRef}
        className={`grid-scroller cursor-${cursor}`}
        onScroll={onScroll}
        onMouseDown={onMouseDown}
        onMouseMove={onMouseMoveHover}
        onDoubleClick={onDoubleClick}
        onContextMenu={onContextMenu}
        data-testid="grid"
      >
        <div style={{ width: spacerW, height: spacerH }} />
      </div>
      <textarea
        ref={editorRef}
        className={`cell-editor${showEditor ? ' visible' : ''}`}
        aria-label="Editor de celda"
        data-testid="cell-editor"
        spellCheck={false}
        autoCapitalize="off"
        autoComplete="off"
        style={{
          left: Math.max(layout.headerW, er.x),
          top: Math.max(layout.headerH, er.y),
          width: Math.max(10, edW + (er.x < layout.headerW ? er.x - layout.headerW : 0)),
          height: edH,
          font: fontFor(editStyle, zoom),
          color: textColor(theme, editStyle.color, editStyle.fill),
          background: editStyle.fill ?? theme.bg,
          textAlign: editStyle.hAlign ?? 'left',
          whiteSpace: editStyle.wrap ? 'pre-wrap' : 'pre',
        }}
        defaultValue=""
        onChange={onEditorChange}
        onKeyDown={onKeyDown}
        onKeyUp={syncCaret}
        onClick={syncCaret}
        onSelect={syncCaret}
        onCompositionStart={onCompositionStart}
        onCopy={(e) => onCopy(e)}
        onCut={(e) => onCopy(e, true)}
        onPaste={onPaste}
        onBlur={(e) => {
          if (!wb.edit) e.currentTarget.value = '';
        }}
        readOnly={!!edit && edit.origin === 'bar'}
      />
      {meta.filter && Array.from({ length: meta.filter.range.c2 - meta.filter.range.c1 + 1 }, (_,i) => meta.filter!.range.c1+i).map(c => {
        const r = meta.filter!.range.r1;
        const rect = layout.rectOf(r,c);
        if (!layout.cols.sizeOf(c) || !layout.rows.sizeOf(r) || rect.x + rect.w <= layout.headerW || rect.y < layout.headerH || rect.y >= layout.viewH || rect.x >= layout.viewW) return null;
        return <button key={c} className={`grid-filter${meta.filter!.criteria[c] ? ' filtered' : ''}`}
          aria-label={`Filtrar columna ${c + 1}`} style={{left:rect.x+rect.w-20,top:rect.y+2,height:Math.min(rect.h-4,24)}}
          onClick={() => onFilter(c)}>{meta.filter!.criteria[c]
            ? <svg viewBox="0 0 16 16" width="12" height="12" aria-hidden="true"><path d="M2 3h12l-5 6v4H7V9z" fill="currentColor" /></svg>
            : '▾'}</button>;
      })}
      {dropdownOptions.length > 0 && er.x >= layout.headerW && er.y >= layout.headerH && er.x < layout.viewW && er.y < layout.viewH &&
        <select className="cell-validation-list" aria-label="Elegir valor de la lista"
          style={{left:er.x+er.w-20,top:er.y+1,width:20,height:Math.max(18,er.h-2)}} value=""
          onChange={e => {
            wb.beginEdit({text:e.target.value});
            commit('none');
            focusEditor();
          }}><option value="" disabled>▾</option>{dropdownOptions.map(v => <option key={v} value={v}>{v}</option>)}</select>}
      {!edit && validation?.inputMessage && <div className="validation-hint">{validation.inputMessage}</div>}
      {acVisible && ac && (
        <FunctionList items={ac.items} index={Math.min(acIndex, ac.items.length - 1)} x={Math.max(layout.headerW, er.x)} y={Math.max(layout.headerH, er.y) + edH + 2} onPick={pickAutocomplete} />
      )}
      {hint && edit?.origin === 'cell' && <FunctionHint name={hint} x={Math.max(layout.headerW, er.x)} y={Math.max(layout.headerH, er.y) + edH + 2} />}
    </div>
  );
}
