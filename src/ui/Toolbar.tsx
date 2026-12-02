import { DEFAULT_FONT, DEFAULT_FONT_SIZE, type HAlign, type VAlign } from '../engine/types';
import { NUMBER_FORMATS } from '../engine/format';
import type { BorderPreset, Workbook } from '../engine/workbook';
import { Icons } from './icons';
import { ColorPalette, Dropdown, type MenuItem } from './Menu';
import { BUNDLED_FONTS, fontLabel, fontStack } from './fonts';
import { useState } from 'react';

export const FONTS = [
  'Arial',
  'Calibri',
  'Cambria',
  'Carlito',
  'Comic Sans MS',
  'Consolas',
  'Courier New',
  'DejaVu Sans',
  'Georgia',
  'Liberation Sans',
  'Liberation Serif',
  'Roboto',
  'Segoe UI',
  'Tahoma',
  'Times New Roman',
  'Trebuchet MS',
  'Verdana',
  ...BUNDLED_FONTS.filter(f => !['Carlito','Roboto'].includes(f)),
];
const SIZES = [6, 7, 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

interface Props {
  wb: Workbook;
  run: (cmd: string) => void;
  /** Ejecuta una acción sobre el libro confirmando antes la edición en curso. */
  act: (fn: () => void) => void;
  showInstall: boolean;
}

export function Toolbar({ wb, run, act, showInstall }: Props) {
  const [expanded,setExpanded] = useState(false);
  const { row, col } = wb.selection.active;
  const st = wb.styleAt(row, col);
  const font = st.fontFamily ?? DEFAULT_FONT;
  const size = st.fontSize ?? DEFAULT_FONT_SIZE;
  const fmt = st.numFmt ?? 'General';
  const merged = wb.canUnmerge();

  const toggle = (key: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap') => act(() => wb.toggleStyle(key));
  const align = (a: HAlign) => act(() => wb.setStyleProp('hAlign', st.hAlign === a ? undefined : a, 'Alinear'));
  const valign = (a: VAlign) => act(() => wb.setStyleProp('vAlign', st.vAlign === a ? undefined : a, 'Alinear'));

  const borderItems: MenuItem[] = (
    [
      ['all', 'Todos los bordes'],
      ['outline', 'Bordes externos'],
      ['thickOutline', 'Borde externo grueso'],
      ['inside', 'Bordes internos'],
      ['top', 'Borde superior'],
      ['bottom', 'Borde inferior'],
      ['left', 'Borde izquierdo'],
      ['right', 'Borde derecho'],
      ['none', 'Sin bordes'],
    ] as Array<[BorderPreset, string]>
  ).map(([p, label]) => ({ label, onSelect: () => act(() => wb.applyBorders(p)) }));

  const known = NUMBER_FORMATS.some((f) => f.code === fmt);
  const btn = (title: string, content: React.ReactNode, onClick: () => void, pressed = false, testId?: string, disabled = false) => (
    <button
      type="button"
      className={`tb-btn${pressed ? ' pressed' : ''}`}
      title={title}
      aria-label={title}
      aria-pressed={pressed}
      data-testid={testId}
      disabled={disabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    >
      {content}
    </button>
  );

  return (
    <>
    <div className="mobile-quick-tools" role="toolbar" aria-label="Acciones rápidas">
      {btn('Deshacer (Ctrl+Z)', Icons.undo, () => run('undo'), false, undefined, !wb.canUndo)}
      {btn('Rehacer (Ctrl+Y)', Icons.redo, () => run('redo'), false, undefined, !wb.canRedo)}
      {btn('Guardar (Ctrl+S)', Icons.save, () => run('save'))}
      <button type="button" className={`mobile-format-toggle${expanded ? ' pressed' : ''}`}
        aria-label="Herramientas de formato"
        aria-expanded={expanded} aria-controls="format-toolbar"
        onMouseDown={e => e.preventDefault()} onClick={() => setExpanded(v => !v)}>
        <b>Aa</b> Formato {expanded ? '▴' : '▾'}
      </button>
    </div>
    <div id="format-toolbar" className={`toolbar${expanded ? ' mobile-expanded' : ''}`} role="toolbar" aria-label="Formato">
      {btn('Deshacer (Ctrl+Z)', Icons.undo, () => run('undo'), false, 'undo', !wb.canUndo)}
      {btn('Rehacer (Ctrl+Y)', Icons.redo, () => run('redo'), false, 'redo', !wb.canRedo)}
      {btn('Guardar (Ctrl+S)', Icons.save, () => run('save'))}
      {btn('Imprimir o exportar PDF (Ctrl+P)', Icons.print, () => run('print'))}
      <span className="tb-sep" />
      <select
        className="tb-select font"
        title="Fuente"
        aria-label="Fuente"
        value={font}
        onChange={(e) => {
          const v = e.currentTarget.value;
          act(() => wb.setStyleProp('fontFamily', v === DEFAULT_FONT ? undefined : v, 'Fuente'));
        }}
      >
        {(FONTS.includes(font) ? FONTS : [font, ...FONTS]).map((f) => (
          <option key={f} value={f} style={{ fontFamily: fontStack(f) }}>
            {fontLabel(f)}
          </option>
        ))}
      </select>
      <select
        className="tb-select size"
        title="Tamaño de fuente"
        aria-label="Tamaño de fuente"
        value={size}
        onChange={(e) => {
          const v = Number(e.currentTarget.value);
          act(() => wb.setStyleProp('fontSize', v === DEFAULT_FONT_SIZE ? undefined : v, 'Tamaño de fuente'));
        }}
      >
        {(SIZES.includes(size) ? SIZES : [...SIZES, size].sort((a, b) => a - b)).map((s) => (
          <option key={s} value={s}>
            {s}
          </option>
        ))}
      </select>
      <span className="tb-sep" />
      {btn('Negrita (Ctrl+B)', <b className="glyph">N</b>, () => toggle('bold'), !!st.bold, 'bold')}
      {btn('Cursiva (Ctrl+I)', <i className="glyph serif">K</i>, () => toggle('italic'), !!st.italic, 'italic')}
      {btn('Subrayado (Ctrl+U)', <u className="glyph">S</u>, () => toggle('underline'), !!st.underline)}
      {btn('Tachado (Ctrl+5)', <s className="glyph">ab</s>, () => toggle('strike'), !!st.strike)}
      <Dropdown
        title="Color de texto"
        label={
          <span className="color-btn">
            <span className="glyph">A</span>
            <span className="color-bar" style={{ background: st.color ?? 'currentColor' }} />
          </span>
        }
      >
        {(close) => (
          <ColorPalette
            noneLabel="Automático"
            onPick={(c) => {
              close();
              act(() => wb.setStyleProp('color', c, 'Color de texto'));
            }}
          />
        )}
      </Dropdown>
      <Dropdown
        title="Color de relleno"
        testId="fill-color"
        label={
          <span className="color-btn">
            {Icons.fill}
            <span className="color-bar" style={{ background: st.fill ?? 'transparent' }} />
          </span>
        }
      >
        {(close) => (
          <ColorPalette
            noneLabel="Sin relleno"
            onPick={(c) => {
              close();
              act(() => wb.setStyleProp('fill', c, 'Color de relleno'));
            }}
          />
        )}
      </Dropdown>
      <Dropdown title="Bordes" label={<>{Icons.borders}{Icons.chevron}</>} items={borderItems} />
      <span className="tb-sep" />
      {btn('Alinear a la izquierda', Icons.alignLeft, () => align('left'), st.hAlign === 'left')}
      {btn('Centrar', Icons.alignCenter, () => align('center'), st.hAlign === 'center')}
      {btn('Alinear a la derecha', Icons.alignRight, () => align('right'), st.hAlign === 'right')}
      {btn('Alinear arriba', Icons.vTop, () => valign('top'), st.vAlign === 'top')}
      {btn('Alinear al medio', Icons.vMiddle, () => valign('middle'), st.vAlign === 'middle')}
      {btn('Alinear abajo', Icons.vBottom, () => valign('bottom'), !st.vAlign || st.vAlign === 'bottom')}
      {btn('Ajustar texto', Icons.wrap, () => toggle('wrap'), !!st.wrap)}
      {btn(merged ? 'Separar celdas' : 'Combinar y centrar', Icons.merge, () => run(merged ? 'unmerge' : 'merge'), merged, 'merge')}
      <span className="tb-sep" />
      <select
        className="tb-select numfmt"
        title="Formato de número"
        aria-label="Formato de número"
        data-testid="numfmt"
        value={known ? fmt : '__custom'}
        onChange={(e) => {
          const v = e.currentTarget.value;
          if (v === '__more') run('customFormat');
          else if (v !== '__custom') act(() => wb.setNumFmt(v));
        }}
      >
        {NUMBER_FORMATS.map((f) => (
          <option key={f.code} value={f.code}>
            {f.label}
            {f.example ? ` (${f.example})` : ''}
          </option>
        ))}
        {!known && <option value="__custom">Personalizado: {fmt}</option>}
        <option value="__more">Formato personalizado…</option>
      </select>
      {btn('Formato de moneda', <span className="glyph">$</span>, () => act(() => wb.setNumFmt('"$"#,##0.00')))}
      {btn('Formato de porcentaje', <span className="glyph">%</span>, () => act(() => wb.setNumFmt('0%')))}
      {btn('Separador de miles', <span className="glyph small">000</span>, () => act(() => wb.setNumFmt('#,##0.00')))}
      {btn('Aumentar decimales', <span className="glyph small">.0+</span>, () => act(() => wb.changeDecimals(1)))}
      {btn('Disminuir decimales', <span className="glyph small">.0−</span>, () => act(() => wb.changeDecimals(-1)))}
      <span className="tb-sep" />
      {btn('Autosuma (Alt+=)', Icons.sum, () => run('autoSum'), false, 'autosum')}
      {btn('Formato condicional', Icons.cond, () => run('condFormat'))}
      <Dropdown
        title="Inmovilizar paneles"
        label={<>{Icons.freeze}{Icons.chevron}</>}
        items={[
          { label: 'Inmovilizar en la celda activa', onSelect: () => run('freeze') },
          { label: 'Inmovilizar fila superior', onSelect: () => run('freezeTopRow') },
          { label: 'Inmovilizar primera columna', onSelect: () => run('freezeFirstCol') },
          { label: 'Movilizar paneles', onSelect: () => run('unfreeze'), disabled: !wb.meta.freeze.rows && !wb.meta.freeze.cols },
        ]}
      />
      {showInstall && (
        <span className="toolbar-install">
          <span className="tb-sep" />
          {btn('Instalar ZCalc como aplicación', <>{Icons.install}<span className="tb-text">Instalar</span></>, () => run('install'))}
        </span>
      )}
    </div>
    </>
  );
}
