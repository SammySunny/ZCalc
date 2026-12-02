import { useState } from 'react';
import { rangeName } from '../engine/address';
import { COND_OPERATORS } from '../engine/condformat';
import type { CondOperator, CondRule } from '../engine/types';
import type { Workbook } from '../engine/workbook';
import { SAVE_FORMATS, type SaveFormat } from '../io/formats';
import { newRuleId } from '../engine/ids';
import type { DocMeta } from '../storage/db';
import { Modal } from './Menu';

// ---------- Genéricos ----------

export function PromptDialog(props: {
  title: string;
  label: string;
  initial: string;
  hint?: string;
  onSubmit: (v: string) => void;
  onClose: () => void;
}) {
  const [value, setValue] = useState(props.initial);
  const submit = () => {
    props.onClose();
    props.onSubmit(value);
  };
  return (
    <Modal
      title={props.title}
      onClose={props.onClose}
      footer={
        <>
          <button type="button" onClick={props.onClose}>
            Cancelar
          </button>
          <button type="button" className="primary" onClick={submit}>
            Aceptar
          </button>
        </>
      }
    >
      <label className="field">
        {props.label}
        <input
          value={value}
          onChange={(e) => setValue(e.currentTarget.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              submit();
            }
          }}
        />
      </label>
      {props.hint && <p className="hint">{props.hint}</p>}
    </Modal>
  );
}

export function ConfirmDialog(props: { title: string; message: string; confirmLabel: string; danger?: boolean; onConfirm: () => void; onClose: () => void }) {
  return (
    <Modal
      title={props.title}
      onClose={props.onClose}
      footer={
        <>
          <button type="button" onClick={props.onClose}>
            Cancelar
          </button>
          <button
            type="button"
            className={`primary${props.danger ? ' danger' : ''}`}
            onClick={() => {
              props.onClose();
              props.onConfirm();
            }}
          >
            {props.confirmLabel}
          </button>
        </>
      }
    >
      <p>{props.message}</p>
    </Modal>
  );
}

// ---------- Guardar como (sin acceso al sistema de archivos) ----------

export function SaveAsDialog(props: { initialName: string; initialFormat: SaveFormat; onSave: (name: string, format: SaveFormat) => void; onClose: () => void }) {
  const [name, setName] = useState(props.initialName);
  const [format, setFormat] = useState<SaveFormat>(props.initialFormat);
  const submit = () => {
    props.onClose();
    props.onSave(name.trim() || 'Libro', format);
  };
  return (
    <Modal
      title="Guardar como"
      onClose={props.onClose}
      footer={
        <>
          <button type="button" onClick={props.onClose}>
            Cancelar
          </button>
          <button type="button" className="primary" onClick={submit}>
            Descargar
          </button>
        </>
      }
    >
      <label className="field">
        Nombre del archivo
        <input value={name} onChange={(e) => setName(e.currentTarget.value)} onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              submit();
            }
          }} />
      </label>
      <label className="field">
        Formato
        <select value={format} onChange={(e) => setFormat(e.currentTarget.value as SaveFormat)}>
          {(Object.keys(SAVE_FORMATS) as SaveFormat[]).map((f) => (
            <option key={f} value={f}>
              {SAVE_FORMATS[f].label}
            </option>
          ))}
        </select>
      </label>
      <p className="hint">Este navegador no permite escribir directamente en el disco: el archivo se descargará.</p>
    </Modal>
  );
}

// ---------- Formato condicional ----------

type RuleKind = 'cellIs' | 'containsText' | 'colorScale';

const PRESETS: Array<{ label: string; fill: string; color: string }> = [
  { label: 'Relleno rojo claro con texto rojo oscuro', fill: '#FFC7CE', color: '#9C0006' },
  { label: 'Relleno amarillo con texto amarillo oscuro', fill: '#FFEB9C', color: '#9C5700' },
  { label: 'Relleno verde con texto verde oscuro', fill: '#C6EFCE', color: '#006100' },
  { label: 'Relleno rojo claro', fill: '#FFC7CE', color: '' },
  { label: 'Texto rojo', fill: '', color: '#FF0000' },
];

function describe(rule: CondRule): string {
  if (rule.type === 'colorScale') return `Escala de colores ${rule.minColor} → ${rule.maxColor}`;
  if (rule.type === 'containsText') return `Texto que contiene "${rule.text}"`;
  return `Valor ${COND_OPERATORS[rule.operator].toLowerCase()} ${rule.value1}${rule.operator === 'between' ? ` y ${rule.value2}` : ''}`;
}

export function CondFormatDialog({ wb, act, onClose }: { wb: Workbook; act: (fn: () => void) => void; onClose: () => void }) {
  const [rangeText, setRangeText] = useState(rangeName(wb.clampToUsed(wb.selection.range, true)));
  const [kind, setKind] = useState<RuleKind>('cellIs');
  const [operator, setOperator] = useState<CondOperator>('greaterThan');
  const [v1, setV1] = useState('');
  const [v2, setV2] = useState('');
  const [preset, setPreset] = useState(0);
  const [minColor, setMinColor] = useState('#F8696B');
  const [maxColor, setMaxColor] = useState('#63BE7B');
  const [error, setError] = useState('');
  const rules = wb.meta.condFormats;

  const add = () => {
    const parsed = wb.parseRefWithSheet(rangeText);
    if (!parsed || parsed.sheet !== wb.active) {
      setError('Rango inválido (debe ser de esta hoja).');
      return;
    }
    const p = PRESETS[preset];
    const style = { fill: p.fill || undefined, color: p.color || undefined };
    let rule: CondRule;
    if (kind === 'colorScale') rule = { id: newRuleId(), range: parsed.range, type: 'colorScale', minColor, maxColor };
    else if (kind === 'containsText') {
      if (!v1) return setError('Escribí el texto a buscar.');
      rule = { id: newRuleId(), range: parsed.range, type: 'containsText', text: v1, style };
    } else {
      if (!v1 || (operator === 'between' && !v2)) return setError('Completá los valores.');
      rule = { id: newRuleId(), range: parsed.range, type: 'cellIs', operator, value1: v1, value2: operator === 'between' ? v2 : undefined, style };
    }
    setError('');
    act(() => wb.setCondFormats([...rules, rule]));
    setV1('');
    setV2('');
  };

  return (
    <Modal title="Formato condicional" onClose={onClose} wide footer={<button type="button" className="primary" onClick={onClose}>Listo</button>}>
      <div className="cf-grid">
        <label className="field">
          Aplicar al rango
          <input value={rangeText} onChange={(e) => setRangeText(e.currentTarget.value)} />
        </label>
        <label className="field">
          Tipo de regla
          <select value={kind} onChange={(e) => setKind(e.currentTarget.value as RuleKind)}>
            <option value="cellIs">Valor de la celda</option>
            <option value="containsText">Texto que contiene</option>
            <option value="colorScale">Escala de 2 colores</option>
          </select>
        </label>
        {kind === 'cellIs' && (
          <div className="field-row">
            <select aria-label="Operador" value={operator} onChange={(e) => setOperator(e.currentTarget.value as CondOperator)}>
              {Object.entries(COND_OPERATORS).map(([k, v]) => (
                <option key={k} value={k}>
                  {v}
                </option>
              ))}
            </select>
            <input aria-label="Valor" placeholder="Valor o =fórmula" value={v1} onChange={(e) => setV1(e.currentTarget.value)} />
            {operator === 'between' && <input aria-label="Segundo valor" placeholder="y" value={v2} onChange={(e) => setV2(e.currentTarget.value)} />}
          </div>
        )}
        {kind === 'containsText' && (
          <label className="field">
            Texto
            <input value={v1} onChange={(e) => setV1(e.currentTarget.value)} />
          </label>
        )}
        {kind !== 'colorScale' ? (
          <label className="field">
            Formato
            <select value={preset} onChange={(e) => setPreset(Number(e.currentTarget.value))}>
              {PRESETS.map((p, i) => (
                <option key={i} value={i}>
                  {p.label}
                </option>
              ))}
            </select>
          </label>
        ) : (
          <div className="field-row">
            <label>
              Mínimo <input type="color" value={minColor} onChange={(e) => setMinColor(e.currentTarget.value)} />
            </label>
            <label>
              Máximo <input type="color" value={maxColor} onChange={(e) => setMaxColor(e.currentTarget.value)} />
            </label>
          </div>
        )}
        {error && <p className="error">{error}</p>}
        <button type="button" className="primary" onClick={add}>
          Agregar regla
        </button>
      </div>
      <h3>Reglas de esta hoja</h3>
      {rules.length === 0 && <p className="hint">No hay reglas.</p>}
      <ul className="rule-list">
        {rules.map((r) => (
          <li key={r.id}>
            <span
              className="rule-sample"
              style={r.type === 'colorScale' ? { background: `linear-gradient(90deg, ${r.minColor}, ${r.maxColor})` } : { background: r.style.fill, color: r.style.color }}
            >
              AaBb
            </span>
            <span className="rule-range">{rangeName(r.range)}</span>
            <span className="rule-desc">{describe(r)}</span>
            <button type="button" onClick={() => act(() => wb.setCondFormats(rules.filter((x) => x.id !== r.id)))}>
              Eliminar
            </button>
          </li>
        ))}
      </ul>
    </Modal>
  );
}

// ---------- Nombres definidos ----------

export function NamesDialog({ wb, act, onClose }: { wb: Workbook; act: (fn: () => void) => void; onClose: () => void }) {
  const [name, setName] = useState('');
  const [ref, setRef] = useState(`${wb.meta.name}!${rangeName(wb.selection.range)}`);
  const [error, setError] = useState('');
  const names = wb.listNames();
  return (
    <Modal title="Nombres definidos" onClose={onClose} wide footer={<button type="button" className="primary" onClick={onClose}>Listo</button>}>
      <div className="field-row">
        <input aria-label="Nombre" placeholder="Nombre (ej. Ventas)" value={name} onChange={(e) => setName(e.currentTarget.value)} />
        <input aria-label="Se refiere a" placeholder="Hoja1!A1:B10" value={ref} onChange={(e) => setRef(e.currentTarget.value)} />
        <button
          type="button"
          className="primary"
          onClick={() => {
            try {
              wb.defineName(name, ref);
              setError('');
              setName('');
            } catch (err) {
              setError((err as Error).message);
            }
          }}
        >
          Definir
        </button>
      </div>
      {error && <p className="error">{error}</p>}
      <p className="hint">Usalos en fórmulas, por ejemplo =SUM(Ventas). También podés escribir un nombre nuevo en el cuadro de nombres.</p>
      <ul className="rule-list">
        {names.map((n) => (
          <li key={n.name}>
            <b className="rule-range">{n.name}</b>
            <span className="rule-desc">{n.expression}</span>
            <button type="button" onClick={() => act(() => wb.removeName(n.name))}>
              Eliminar
            </button>
          </li>
        ))}
        {names.length === 0 && <li className="hint">Todavía no hay nombres.</li>}
      </ul>
    </Modal>
  );
}

// ---------- Recientes ----------

export function RecentDialog(props: { docs: DocMeta[]; currentId: string; onOpen: (id: string) => void; onDelete: (id: string) => void; onClose: () => void }) {
  const fmtDate = (t: number) => new Date(t).toLocaleString('es-AR', { dateStyle: 'short', timeStyle: 'short' });
  return (
    <Modal title="Documentos recientes" onClose={props.onClose} wide>
      <p className="hint">Copias de archivos abiertos o guardados. Los cambios nuevos sin guardar no se conservan al cerrar.
        Los borradores de versiones anteriores siguen disponibles aquí, pero no se abren automáticamente.</p>
      <ul className="recent-list">
        {props.docs.map((d) => (
          <li key={d.id} className={d.id === props.currentId ? 'current' : ''}>
            <button
              type="button"
              className="recent-open"
              onClick={() => {
                props.onClose();
                props.onOpen(d.id);
              }}
            >
              <b>{d.title}</b>
              <span>
                {fmtDate(d.updatedAt)}
                {d.handle ? ` · ${d.handle.name}` : ' · solo en el navegador'}
                {d.unsaved && d.handle ? ' · cambios sin guardar en el archivo' : ''}
              </span>
            </button>
            {d.id !== props.currentId && (
              <button type="button" onClick={() => props.onDelete(d.id)} aria-label={`Eliminar ${d.title}`}>
                Eliminar
              </button>
            )}
          </li>
        ))}
      </ul>
    </Modal>
  );
}

// ---------- Buscar y reemplazar ----------

export function FindDialog({ wb, act, onClose }: { wb: Workbook; act: (fn: () => void) => void; onClose: () => void }) {
  const [query, setQuery] = useState('');
  const [replace, setReplace] = useState('');
  const [msg, setMsg] = useState('');
  const findNext = () => {
    const found = wb.find(query, wb.selection.active);
    if (found) {
      wb.selectCell(found.row, found.col);
      setMsg('');
    } else setMsg('No se encontraron coincidencias en esta hoja.');
  };
  const replaceAll = () => {
    if (!query) return;
    let n = 0;
    act(() => {
      n = replaceInSheet(wb, query, replace);
    });
    setMsg(n ? `Se reemplazaron ${n} celdas.` : 'No se encontraron coincidencias en valores (las fórmulas no se modifican).');
  };
  return (
    <Modal
      title="Buscar y reemplazar"
      onClose={onClose}
      footer={
        <>
          <button type="button" onClick={replaceAll}>
            Reemplazar todo
          </button>
          <button type="button" className="primary" onClick={findNext}>
            Buscar siguiente
          </button>
        </>
      }
    >
      <label className="field">
        Buscar
        <input value={query} onChange={(e) => setQuery(e.currentTarget.value)} onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              findNext();
            }
          }} />
      </label>
      <label className="field">
        Reemplazar con
        <input value={replace} onChange={(e) => setReplace(e.currentTarget.value)} />
      </label>
      {msg && <p className="hint">{msg}</p>}
    </Modal>
  );
}

function replaceInSheet(wb: Workbook, query: string, replacement: string): number {
  const used = wb.usedSize();
  const re = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi');
  const changes: Array<[number, number, string]> = [];
  for (let r = 0; r < used.rows; r++) {
    for (let c = 0; c < used.cols; c++) {
      const v = wb.getValue(r, c);
      if (typeof v !== 'string' || wb.hf.doesCellHaveFormula(wb.addr(r, c))) continue;
      if (re.test(v)) changes.push([r, c, v.replace(re, replacement)]);
      re.lastIndex = 0;
    }
  }
  if (changes.length) {
    wb.transact('Reemplazar', () => {
      for (const [r, c, t] of changes) wb.setCellInput(r, c, t);
    });
  }
  return changes.length;
}

// ---------- Ayuda ----------

const SHORTCUTS: Array<[string, string]> = [
  ['Alt+F1 / F11', 'Crear gráfico / Ver gráficos de la hoja'],
  ['Mayús+F11', 'Nueva hoja'],
  ['Ctrl+1', 'Formato de número personalizado'],
  ['Ctrl+S / Ctrl+Mayús+S', 'Guardar / Guardar como'],
  ['Ctrl+O', 'Abrir'],
  ['Ctrl+P', 'Imprimir o exportar a PDF'],
  ['Ctrl+Z / Ctrl+Y', 'Deshacer / Rehacer'],
  ['Ctrl+C / Ctrl+X / Ctrl+V', 'Copiar / Cortar / Pegar'],
  ['Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5', 'Negrita / Cursiva / Subrayado / Tachado'],
  ['F2', 'Modificar la celda'],
  ['Enter / Mayús+Enter', 'Confirmar y bajar / subir'],
  ['Tab / Mayús+Tab', 'Confirmar y moverse a derecha / izquierda'],
  ['Alt+Enter', 'Nueva línea dentro de la celda'],
  ['Ctrl+Enter', 'Escribir en toda la selección'],
  ['F4', 'Alternar referencias absolutas ($A$1)'],
  ['Ctrl+Flechas', 'Saltar al borde de los datos'],
  ['Mayús+Flechas', 'Extender la selección'],
  ['Ctrl+Inicio / Ctrl+Fin', 'Ir a A1 / a la última celda usada'],
  ['Ctrl+Espacio / Mayús+Espacio', 'Seleccionar columna / fila'],
  ['Ctrl+A', 'Seleccionar todo'],
  ['Ctrl+D / Ctrl+R', 'Rellenar hacia abajo / a la derecha'],
  ['Alt+=', 'Autosuma'],
  ['Ctrl+F', 'Buscar y reemplazar'],
  ['Ctrl+Re Pág / Ctrl+Av Pág', 'Hoja anterior / siguiente'],
  ['Supr', 'Borrar contenido'],
  ['Ctrl+Rueda del mouse', 'Zoom'],
];

export function ShortcutsDialog({ onClose }: { onClose: () => void }) {
  return (
    <Modal title="Atajos de teclado" onClose={onClose} wide>
      <table className="shortcuts">
        <tbody>
          {SHORTCUTS.map(([k, d]) => (
            <tr key={k}>
              <td>
                <kbd>{k}</kbd>
              </td>
              <td>{d}</td>
            </tr>
          ))}
        </tbody>
      </table>
      <p className="hint">
        Las fórmulas usan nombres de función en inglés (SUM, IF, VLOOKUP…), como en los archivos .xlsx. Podés separar los argumentos con coma o con
        punto y coma.
      </p>
    </Modal>
  );
}

export function AboutDialog({ onClose }: { onClose: () => void }) {
  return (
    <Modal title="Acerca de ZCalc" onClose={onClose}>
      <p>
        <b>ZCalc {__APP_VERSION__}</b> — hoja de cálculo instalable que funciona sin conexión y es compatible con archivos .xlsx, .ods y .csv.
      </p>
      <p>
        Software libre bajo la licencia <b>GNU GPL v3</b>. Usa HyperFormula 3.5 (GPLv3) como motor de cálculo, ExcelJS (MIT) y SheetJS Community
        Edition (Apache 2.0) para los archivos, y React (MIT).
      </p>
      <p className="hint">Tus documentos se guardan solo en este dispositivo; nada se envía a ningún servidor.</p>
    </Modal>
  );
}
