import {useState} from 'react';
import {colToName,parseRange,rangeName} from '../engine/address';
import {CHART_TYPES,PIVOT_AGGREGATES,chartData,pivotData} from '../engine/analytics';
import type {ChartSpec,PivotSpec} from '../engine/types';
import type {Workbook} from '../engine/workbook';
import {downloadFile} from '../io/files';
import {Modal} from './Menu';
import {chartSvg} from './chartSvg';

export function ChartsDialog({wb,onClose,create=false}:{wb:Workbook;onClose:()=>void;create?:boolean}) {
  const make=():Omit<ChartSpec,'id'> & {id?:string}=>({
    title:'Gráfico',type:'column',range:wb.dataRange(),header:true,visibleOnly:true,
  });
  const [draft,setDraft]=useState<ReturnType<typeof make>|null>(create?make:null);
  const [ref,setRef]=useState(()=>rangeName(wb.dataRange()));
  const [error,setError]=useState('');
  const dark=document.documentElement.dataset.theme==='dark';
  const patch=(p:Partial<ChartSpec>)=>{if(draft) setDraft({...draft,...p});setError('');};
  const render=(chart:ChartSpec,preview=false)=>{
    try {
      const data=chartData(wb,chart),svg=chartSvg(chart,data,dark);
      return <><div className="chart-preview" dangerouslySetInnerHTML={{__html:svg}} />
        <details className="chart-data"><summary>Ver datos del gráfico</summary>
          <div className="analysis-table"><table><thead><tr><th>Categoría / X</th>{data.series.map((s,i)=><th key={i}>{s.name}</th>)}</tr></thead>
            <tbody>{data.labels.slice(0,30).map((l,i)=><tr key={i}><td>{l}</td>{data.series.map((s,j)=><td key={j}>{s.values[i] ?? '—'}</td>)}</tr>)}</tbody>
          </table></div>{data.labels.length>30 && <p className="hint">Vista de las primeras 30 filas.</p>}
        </details>
        {!preview && <div className="field-row">
          <button onClick={()=>{setDraft({...chart});setRef(rangeName(chart.range));setError('');}}>Editar gráfico</button>
          <button onClick={()=>{
            const bytes=new TextEncoder().encode(chartSvg(chart,data));
            downloadFile(`${chart.title.replace(/[\\/:*?"<>|]/g,'_') || 'grafico'}.svg`,bytes.buffer as ArrayBuffer,'image/svg+xml');
          }}>Descargar SVG</button>
          <button onClick={()=>wb.removeChart(chart.id)}>Eliminar gráfico</button>
        </div>}</>;
    } catch(e) {return <><p className="error">{(e as Error).message}</p>{!preview && <div className="field-row">
      <button onClick={()=>{setDraft({...chart});setRef(rangeName(chart.range));}}>Corregir rango</button>
      <button onClick={()=>wb.removeChart(chart.id)}>Eliminar gráfico</button>
    </div>}</>;}
  };
  const parsed=parseRange(ref);
  return <Modal title={draft?'Configurar gráfico':'Gráficos de la hoja'} onClose={onClose} wide footer={<>
    {draft && <button onClick={()=>{setDraft(null);setError('');}}>Cancelar edición</button>}
    {draft && <button className="primary" onClick={()=>{
      if(!parsed) return setError('Rango inválido.');
      try {wb.saveChart({...draft,range:parsed,title:draft.title.trim() || 'Gráfico'});setDraft(null);setError('');}
      catch(e){setError((e as Error).message);}
    }}>Guardar gráfico</button>}
    <button onClick={onClose}>Cerrar</button>
  </>}>
    {draft ? <>
      <label className="field">Título del gráfico<input value={draft.title} maxLength={120} onChange={e=>patch({title:e.target.value})} /></label>
      <div className="field-row">
        <label className="field">Tipo de gráfico<select aria-label="Tipo de gráfico" value={draft.type} onChange={e=>patch({type:e.target.value as ChartSpec['type']})}>
          {Object.entries(CHART_TYPES).map(([k,v])=><option value={k} key={k}>{v}</option>)}
        </select></label>
        <label className="field">Rango del gráfico<input value={ref} onChange={e=>setRef(e.target.value)} /></label>
      </div>
      <label className="analysis-check"><input type="checkbox" checked={draft.header} onChange={e=>patch({header:e.target.checked})} /> Primera fila con encabezados</label>
      <label className="analysis-check"><input type="checkbox" checked={draft.visibleOnly} onChange={e=>patch({visibleOnly:e.target.checked})} /> Solo datos visibles (respetar filtros)</label>
      <p className="hint">Primera columna: categorías o eje X. Las restantes son series de números. Torta usa una sola serie y no admite negativos.
        Los gráficos se recalculan al cambiar sus celdas. Máximo 1000 filas y 12 series.</p>
      {parsed && render({...draft,id:draft.id ?? 'preview',range:parsed},true)}
      {error && <p className="error" role="alert">{error}</p>}
    </> : <>
      <button className="primary" onClick={()=>{setDraft(make());setRef(rangeName(wb.dataRange()));}}>Nuevo gráfico</button>
      {!wb.meta.charts.length && <p>No hay gráficos en esta hoja. Seleccioná una tabla y creá el primero.</p>}
      {wb.meta.charts.map(chart=><section className="chart-card" key={chart.id}>{render(chart)}</section>)}
    </>}
  </Modal>;
}

export function PivotDialog({wb,onClose}:{wb:Workbook;onClose:()=>void}) {
  const initial=wb.meta.pivot;
  const range=initial?.range ?? wb.dataRange();
  const [spec,setSpec]=useState<PivotSpec>(initial ?? {
    sourceSheet:wb.meta.name,range,rowFields:[range.c1],columnField:null,
    valueField:Math.min(range.c2,range.c1+1),aggregate:'sum',visibleOnly:false,
  });
  const [ref,setRef]=useState(rangeName(range));
  const [error,setError]=useState('');
  const [preview,setPreview]=useState<ReturnType<typeof pivotData>|null>(null);
  const source=wb.sheets.findIndex(s=>s.name===spec.sourceSheet);
  const r=parseRange(ref);
  const fields=r?Array.from({length:Math.min(256,r.c2-r.c1+1)},(_,i)=>r.c1+i):[];
  const patch=(p:Partial<PivotSpec>)=>{setSpec({...spec,...p,invalid:false});setPreview(null);setError('');};
  const select=(label:string,value:number,onChange:(n:number)=>void,optional=false)=><label className="field">{label}
    <select aria-label={label} value={value} onChange={e=>onChange(Number(e.target.value))}>
      {optional && <option value={-1}>Ninguno</option>}
      {fields.map(c=><option key={c} value={c}>{colToName(c)} · {source>=0 && r?wb.getDisplay(r.r1,c,source).text:''}</option>)}
    </select></label>;
  const current=()=>{if(!r) throw new Error('Rango de origen inválido.');return {...spec,range:r,invalid:false};};
  return <Modal title={initial?'Editar tabla dinámica':'Crear tabla dinámica'} onClose={onClose} wide footer={<>
    <button onClick={onClose}>Cancelar</button>
    <button onClick={()=>{try{setPreview(pivotData(wb,current()));setError('');}catch(e){setError((e as Error).message);}}}>Vista previa</button>
    <button className="primary" onClick={()=>{
      try {
        const p=current();
        if(initial) wb.refreshPivot(p);else wb.createPivot(p);
        onClose();
      }catch(e){setError((e as Error).message);}
    }}>{initial?'Actualizar tabla':'Crear resumen'}</button>
  </>}>
    <label className="field">Hoja de origen<select aria-label="Hoja de origen" value={spec.sourceSheet} onChange={e=>{
      const index=wb.sheets.findIndex(s=>s.name===e.target.value),u=wb.usedSize(index);
      const nr={r1:0,c1:0,r2:Math.max(1,u.rows-1),c2:Math.max(1,u.cols-1)};
      patch({sourceSheet:e.target.value,range:nr,rowFields:[0],valueField:1,columnField:null,filter:undefined});setRef(rangeName(nr));
    }}>
      {wb.sheets.filter(s=>!initial || s.hfId!==wb.meta.hfId).map(s=><option key={s.hfId} value={s.name}>{s.name}</option>)}
    </select></label>
    <label className="field">Rango de origen (incluye encabezados)<input value={ref} onChange={e=>{setRef(e.target.value);setPreview(null);}} /></label>
    <div className="field-row">
      {[0,1,2].map(i=><div key={i}>{select(`Campo de filas ${i+1}`,spec.rowFields[i] ?? -1,n=>{
        const fields=[...spec.rowFields];if(n<0) fields.splice(i);else fields[i]=n;patch({rowFields:fields});
      },i>0)}</div>)}
    </div>
    <div className="field-row">
      {select('Campo de columnas',spec.columnField ?? -1,n=>patch({columnField:n<0?null:n}),true)}
      {select('Campo de valores',spec.valueField,n=>patch({valueField:n}))}
      <label className="field">Operación<select aria-label="Operación" value={spec.aggregate} onChange={e=>patch({aggregate:e.target.value as PivotSpec['aggregate']})}>
        {Object.entries(PIVOT_AGGREGATES).map(([k,v])=><option key={k} value={k}>{v}</option>)}
      </select></label>
    </div>
    <label className="analysis-check"><input type="checkbox" checked={spec.visibleOnly} onChange={e=>patch({visibleOnly:e.target.checked})} /> Solo filas visibles del origen</label>
    <div className="field-row">
      {select('Filtro opcional',spec.filter?.col ?? -1,n=>patch({filter:n<0?undefined:{col:n,value:''}}),true)}
      {spec.filter && <label className="field">Valor exacto del filtro<input value={spec.filter.value} onChange={e=>patch({filter:{...spec.filter!,value:e.target.value}})} /></label>}
    </div>
    <p className="hint">Se genera una hoja de resumen separada. Los totales se calculan desde los registros originales,
      también para promedios. Para incorporar cambios nuevos usá Datos → Actualizar tabla dinámica.
      {initial?' Actualizar reemplaza el contenido y formato de esta hoja dedicada.':''}
      En Excel se exporta el resultado como celdas, no como una tabla dinámica nativa.</p>
    {error && <p className="error" role="alert">{error}</p>}
    {preview && <><p>{preview.sourceRows} registros incluidos · {preview.cells.length-2} grupos</p>
      <div className="analysis-table"><table><tbody>{preview.cells.slice(0,12).map((row,i)=><tr key={i}>
        {row.map((v,j)=><td key={j}>{typeof v==='string' && v.startsWith("'")?v.slice(1):v}</td>)}
      </tr>)}</tbody></table></div>
    </>}
  </Modal>;
}
