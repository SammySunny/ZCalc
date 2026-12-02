import { useState } from 'react';
import { colToName, parseRange, rangeName } from '../engine/address';
import { FILTER_OPS } from '../engine/datatools';
import { newRuleId } from '../engine/ids';
import type { FilterCriterion, FilterOp, Range, ValidationOperator, ValidationRule } from '../engine/types';
import { VALIDATION_OPERATORS, VALIDATION_TYPES, ValidationError } from '../engine/validation';
import type { Workbook } from '../engine/workbook';
import { Modal } from './Menu';

type Props = { wb: Workbook; onClose: () => void };

export function SortDialog({ wb, onClose }: Props) {
  const initial = wb.dataRange();
  const [ref, setRef] = useState(rangeName(initial));
  const [header, setHeader] = useState(wb.detectHeader(initial));
  const [keys, setKeys] = useState([{ col: Math.max(initial.c1, Math.min(initial.c2, wb.selection.active.col)), desc: false }]);
  const [error, setError] = useState('');
  const range = parseRange(ref) ?? initial;
  const cols = Array.from({ length: Math.min(1000, range.c2 - range.c1 + 1) }, (_, i) => range.c1 + i);
  return <Modal title="Ordenar datos" onClose={onClose} footer={<>
    <button onClick={onClose}>Cancelar</button>
    <button className="primary" onClick={() => {
      const r = parseRange(ref);
      if (!r || keys.some(k => k.col < r.c1 || k.col > r.c2)) return setError('Revisá el rango y las columnas elegidas.');
      try { wb.sort(r, keys, header); onClose(); } catch (e) { setError((e as Error).message); }
    }}>Ordenar</button>
  </>}>
    <label className="field">Rango completo de la tabla<input value={ref} onChange={e => setRef(e.target.value)} /></label>
    <p className="hint">Se mueven juntas todas las celdas del rango indicado. Incluí todas las columnas relacionadas.</p>
    <label><input type="checkbox" checked={header} onChange={e => setHeader(e.target.checked)} /> Los datos tienen encabezados</label>
    {keys.map((key, i) => <div className="field-row" key={i}>
      <select aria-label={`Columna de orden ${i + 1}`} value={key.col} onChange={e => setKeys(keys.map((k,j) => j === i ? { ...k, col: Number(e.target.value) } : k))}>
        {cols.map(c => <option key={c} value={c}>{header ? wb.getDisplay(range.r1,c).text || colToName(c) : colToName(c)}</option>)}
      </select>
      <select aria-label={`Sentido ${i + 1}`} value={String(key.desc)} onChange={e => setKeys(keys.map((k,j) => j === i ? { ...k, desc: e.target.value === 'true' } : k))}>
        <option value="false">Ascendente (A → Z)</option><option value="true">Descendente (Z → A)</option>
      </select>
      {keys.length > 1 && <button onClick={() => setKeys(keys.filter((_,j) => j !== i))}>Quitar</button>}
    </div>)}
    <button onClick={() => setKeys([...keys, { col: cols.find(c => !keys.some(k => k.col === c)) ?? cols[0], desc: false }])}>Agregar criterio</button>
    {error && <p className="error">{error}</p>}
  </Modal>;
}

export function FilterDialog({ wb, col, onClose }: Props & { col: number }) {
  const f = wb.meta.filter!;
  const current = f.criteria[col];
  const options = wb.filterValues(col);
  const values = options.hasBlank ? [...options.values, ''] : options.values;
  const [selected, setSelected] = useState(new Set(current?.values ?? values));
  const [query, setQuery] = useState('');
  const [custom, setCustom] = useState(!!current?.condition);
  const [op, setOp] = useState<FilterOp>(current?.condition?.op ?? 'contains');
  const [v1, setV1] = useState(current?.condition?.value1 ?? '');
  const [v2, setV2] = useState(current?.condition?.value2 ?? '');
  const shown = values.filter(v => (v || '(Vacías)').toLowerCase().includes(query.toLowerCase()));
  return <Modal title={`Filtrar: ${wb.getDisplay(f.range.r1,col).text || colToName(col)}`} onClose={onClose} footer={<>
    <button onClick={() => { wb.setFilterCriterion(col,null); onClose(); }}>Borrar filtro de esta columna</button>
    <button className="primary" onClick={() => {
      const crit: FilterCriterion = custom
        ? { condition: { op, value1:v1, value2:v2 } }
        : selected.size === values.length && values.every(v => selected.has(v)) ? {} : { values:[...selected] };
      wb.setFilterCriterion(col,crit); onClose();
    }}>Aplicar filtro</button>
  </>}>
    <label><input type="checkbox" checked={custom} onChange={e => setCustom(e.target.checked)} /> Filtrar por condición</label>
    {custom ? <>
      <label className="field">Condición<select value={op} onChange={e => setOp(e.target.value as FilterOp)}>{Object.entries(FILTER_OPS).map(([k,v]) => <option key={k} value={k}>{v}</option>)}</select></label>
      <label className="field">Valor<input value={v1} onChange={e => setV1(e.target.value)} /></label>
      {op === 'between' && <label className="field">Segundo valor<input value={v2} onChange={e => setV2(e.target.value)} /></label>}
    </> : <>
      <label className="field">Buscar valores<input value={query} onChange={e => setQuery(e.target.value)} /></label>
      <button onClick={() => setSelected(new Set([...selected,...shown]))}>Seleccionar visibles</button>
      <button onClick={() => setSelected(new Set())}>Ninguno</button>
      <div className="filter-values">{shown.slice(0,1000).map(v => <label key={v}>
        <input type="checkbox" checked={selected.has(v)} onChange={e => {
          const s = new Set(selected); if (e.target.checked) s.add(v); else s.delete(v); setSelected(s);
        }} />{v || '(Vacías)'}
      </label>)}</div>
      {shown.length > 1000 && <p className="hint">Mostrando los primeros 1000 valores. Usá la búsqueda para encontrar otros.</p>}
    </>}
  </Modal>;
}

export function ValidationDialog({ wb, onClose }: Props) {
  const existing = wb.validationAt(wb.selection.active.row,wb.selection.active.col);
  const [ref,setRef] = useState(rangeName(wb.selection.range));
  const [rule,setRule] = useState<ValidationRule>(existing ?? {
    id:newRuleId(), range:wb.selection.range, type:'list', list:'Sí,No',
    allowBlank:true, showDropdown:true, errorStyle:'stop', operator:'between', value1:'0', value2:'100',
  });
  const [error,setError] = useState('');
  const patch = (p: Partial<ValidationRule>) => setRule({...rule,...p});
  return <Modal title="Validación de datos" onClose={onClose} footer={<>
    <button onClick={() => { const r = parseRange(ref); if (r) { wb.clearValidations(r); onClose(); } }}>Borrar validación</button>
    <button onClick={onClose}>Cancelar</button>
    <button className="primary" onClick={() => {
      const range = parseRange(ref);
      if (!range || (rule.type === 'list' ? !rule.list?.trim() : !rule.value1?.trim() ||
        (['between','notBetween'].includes(rule.operator ?? 'between') && !rule.value2?.trim()))) return setError('Completá el rango y los valores.');
      wb.setValidation({...rule, id:newRuleId(), range}); onClose();
    }}>Aplicar validación</button>
  </>}>
    <label className="field">Aplicar al rango<input value={ref} onChange={e => setRef(e.target.value)} /></label>
    <label className="field">Permitir<select value={rule.type} onChange={e => patch({type:e.target.value as ValidationRule['type']})}>{Object.entries(VALIDATION_TYPES).map(([k,v]) => <option key={k} value={k}>{v}</option>)}</select></label>
    {rule.type === 'list' ? <>
      <label className="field">Origen de la lista<input value={rule.list ?? ''} onChange={e => patch({list:e.target.value})} /></label>
      <p className="hint">Valores separados por coma o punto y coma, o un rango como =$A$1:$A$5.</p>
      <label><input type="checkbox" checked={rule.showDropdown} onChange={e => patch({showDropdown:e.target.checked})} /> Mostrar lista desplegable</label>
    </> : <>
      <label className="field">Condición<select value={rule.operator ?? 'between'} onChange={e => patch({operator:e.target.value as ValidationOperator})}>{Object.entries(VALIDATION_OPERATORS).map(([k,v]) => <option key={k} value={k}>{v}</option>)}</select></label>
      <label className="field">{rule.type === 'date' ? 'Fecha o mínimo (dd/mm/aaaa)' : 'Valor o mínimo'}<input value={rule.value1 ?? ''} onChange={e => patch({value1:e.target.value})} /></label>
      {['between','notBetween'].includes(rule.operator ?? 'between') && <label className="field">Máximo<input value={rule.value2 ?? ''} onChange={e => patch({value2:e.target.value})} /></label>}
    </>}
    <label><input type="checkbox" checked={rule.allowBlank} onChange={e => patch({allowBlank:e.target.checked})} /> Permitir vacías</label>
    <label className="field">Mensaje al seleccionar la celda<input value={rule.inputMessage ?? ''} onChange={e => patch({inputMessage:e.target.value})} /></label>
    <label className="field">Ante un valor no válido<select value={rule.errorStyle} onChange={e => patch({errorStyle:e.target.value as ValidationRule['errorStyle']})}><option value="stop">Detener (no permitir)</option><option value="warning">Advertir (permitir si confirma)</option><option value="information">Informar (permitir si confirma)</option></select></label>
    <label className="field">Mensaje de error personalizado<input value={rule.errorMessage ?? ''} onChange={e => patch({errorMessage:e.target.value})} /></label>
    {error && <p className="error">{error}</p>}
  </Modal>;
}

export function ValidationAlert({ error, onClose, onAccept }: { error: ValidationError; onClose: () => void; onAccept: () => void }) {
  return <Modal title={error.rule.errorTitle || 'Valor no válido'} onClose={onClose} footer={<>
    <button className="primary" onClick={onClose}>Volver a editar</button>
    {error.rule.errorStyle !== 'stop' && <button onClick={onAccept}>Aceptar de todos modos</button>}
  </>}><p>{error.message}</p></Modal>;
}

export function DuplicatesDialog({ wb, onClose, onResult }: Props & { onResult: (n: number) => void }) {
  const range: Range = wb.dataRange();
  const cols = Array.from({length:range.c2-range.c1+1},(_,i) => range.c1+i);
  const [header,setHeader] = useState(wb.detectHeader(range));
  const [selected,setSelected] = useState(new Set(cols));
  const [error,setError] = useState('');
  return <Modal title="Quitar duplicados" onClose={onClose} footer={<>
    <button onClick={onClose}>Cancelar</button>
    <button className="primary" disabled={!selected.size} onClick={() => {
      try { const n=wb.removeDuplicates(range,[...selected],header); onClose(); onResult(n); } catch(e) { setError((e as Error).message); }
    }}>Quitar duplicados</button>
  </>}>
    <p>Rango: {rangeName(range)}. Se conserva la primera aparición de cada combinación de valores.</p>
    <label><input type="checkbox" checked={header} onChange={e => setHeader(e.target.checked)} /> Los datos tienen encabezados</label>
    <div className="filter-values">{cols.map(c => <label key={c}><input type="checkbox" checked={selected.has(c)} onChange={e => {
      const s=new Set(selected); if(e.target.checked) s.add(c); else s.delete(c); setSelected(s);
    }} />{header ? wb.getDisplay(range.r1,c).text || colToName(c) : colToName(c)}</label>)}</div>
    {error && <p className="error">{error}</p>}
  </Modal>;
}
