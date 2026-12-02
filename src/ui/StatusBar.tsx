import { formatNumber } from '../engine/format';
import type { Workbook } from '../engine/workbook';

interface Props {
  wb: Workbook;
  zoom: number;
  onZoom: (z: number) => void;
  saveState: string;
}

const fmt = (n: number) => formatNumber(Number(n.toPrecision(12)), 'General');

export function StatusBar({ wb, zoom, onZoom, saveState }: Props) {
  const r = wb.selection.range;
  const multi = r.r1 !== r.r2 || r.c1 !== r.c2;
  const stats = multi ? wb.stats(r) : null;
  const mode = wb.edit ? (wb.edit.point ? 'Señalar' : wb.edit.mode === 'enter' ? 'Introducir' : 'Modificar') : 'Listo';
  return (
    <div className="status-bar" role="status">
      <span className="status-mode">{mode}</span>
      <span className="status-save" title="Guardá tus archivos antes de cerrar. Los cambios sin guardar se perderán y la próxima apertura empezará con una planilla vacía.">{saveState}</span>
      <span className="status-spacer" />
      {stats && stats.numbers > 0 && (
        <span className="status-stats" data-testid="stats">
          Promedio: {fmt(stats.sum / stats.numbers)} &nbsp; Recuento: {stats.count} &nbsp; Mín: {fmt(stats.min)} &nbsp; Máx: {fmt(stats.max)} &nbsp; <b>Suma: {fmt(stats.sum)}</b>
        </span>
      )}
      {stats && stats.numbers === 0 && stats.count > 0 && <span className="status-stats">Recuento: {stats.count}</span>}
      <span className="zoom">
        <button type="button" aria-label="Reducir zoom" onClick={() => onZoom(Math.max(0.5, Math.round((zoom - 0.1) * 10) / 10))}>
          −
        </button>
        <input
          type="range"
          min={50}
          max={200}
          step={10}
          value={Math.round(zoom * 100)}
          aria-label="Zoom"
          onChange={(e) => onZoom(Number(e.currentTarget.value) / 100)}
        />
        <button type="button" aria-label="Aumentar zoom" onClick={() => onZoom(Math.min(2, Math.round((zoom + 0.1) * 10) / 10))}>
          +
        </button>
        <button type="button" className="zoom-pct" title="Restablecer zoom" onClick={() => onZoom(1)}>
          {Math.round(zoom * 100)}%
        </button>
      </span>
    </div>
  );
}
