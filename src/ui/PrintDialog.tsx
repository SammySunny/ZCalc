import {useMemo,useState} from 'react';
import {parseRange,rangeName} from '../engine/address';
import type {PrintSettings} from '../engine/types';
import type {Workbook} from '../engine/workbook';
import {buildPrintHtml,printWorkbook} from '../io/print';
import {Modal} from './Menu';

export function PrintDialog({wb,title,allSheets=false,onClose}:{wb:Workbook;title:string;allSheets?:boolean;onClose:()=>void}) {
  const [settings,setSettings]=useState<PrintSettings>({...wb.meta.print});
  const [all,setAll]=useState(allSheets);
  const [ref,setRef]=useState(settings.area?rangeName(settings.area):'');
  const [preview,setPreview]=useState(false);
  const [error,setError]=useState('');
  const area=ref.trim()?parseRange(ref):null;
  const opts={...settings,area,allSheets:all,title};
  const html=useMemo(()=>{
    if(!preview) return '';
    if(ref.trim() && !area) return '<p>Área de impresión inválida.</p>';
    try {return buildPrintHtml(wb,opts);}catch(e){return `<p>${(e as Error).message.replace(/</g,'&lt;')}</p>`;}
  },[preview,settings,ref,all,wb,title]);
  const patch=(p:Partial<PrintSettings>)=>{setSettings({...settings,...p});setError('');};
  return <Modal title="Imprimir / Exportar PDF" onClose={onClose} wide footer={<>
    <button onClick={onClose}>Cancelar</button>
    <button onClick={()=>setPreview(v=>!v)}>{preview?'Ocultar vista previa':'Vista previa de impresión'}</button>
    <button className="primary" onClick={()=>{
      if(ref.trim() && !area) return setError('Área de impresión inválida.');
      try {
        wb.setPrintSettings({...settings,area});
        printWorkbook(wb,opts);
        onClose();
      }catch(e){setError((e as Error).message);}
    }}>Imprimir / Guardar PDF</button>
  </>}>
    <div className="field-row">
      <label className="field">Papel<select aria-label="Papel" value={settings.paper} onChange={e=>patch({paper:e.target.value as PrintSettings['paper']})}><option>A4</option><option>Letter</option></select></label>
      <label className="field">Orientación<select aria-label="Orientación" value={settings.orientation} onChange={e=>patch({orientation:e.target.value as PrintSettings['orientation']})}><option value="portrait">Vertical</option><option value="landscape">Horizontal</option></select></label>
      <label className="field">Imprimir<select aria-label="Imprimir" value={all?'all':'active'} onChange={e=>setAll(e.target.value==='all')}><option value="active">Hoja activa</option><option value="all">Todas las hojas</option></select></label>
    </div>
    <label className="field">Área (vacía = datos usados)<input value={ref} onChange={e=>setRef(e.target.value)} /></label>
    <button onClick={()=>setRef(rangeName(wb.clampToUsed(wb.selection.range,true)))}>Usar selección actual</button>
    <label className="analysis-check"><input type="checkbox" checked={settings.fitWidth} onChange={e=>patch({fitWidth:e.target.checked})} /> Ajustar al ancho de una página</label>
    <label className="analysis-check"><input type="checkbox" checked={settings.grid} onChange={e=>patch({grid:e.target.checked})} /> Imprimir cuadrícula</label>
    <label className="analysis-check"><input type="checkbox" checked={settings.repeatHeader} onChange={e=>patch({repeatHeader:e.target.checked})} /> Repetir primera fila del área como encabezado</label>
    <label className="analysis-check"><input type="checkbox" checked={settings.charts} onChange={e=>patch({charts:e.target.checked})} /> Incluir gráficos debajo de los datos</label>
    <p className="hint">Las filas y columnas ocultas no se imprimen. En el diálogo del sistema elegí «Guardar como PDF».
      El papel, orientación y escala finales también dependen de ese diálogo. Al imprimir todas las hojas, el área indicada se aplica a todas.</p>
    {settings.repeatHeader && <p className="hint">No se repite una fila si contiene una celda combinada que se extiende hacia otras filas.</p>}
    {error && <p className="error" role="alert">{error}</p>}
    {preview && <iframe title="Vista previa de impresión" className="print-preview" srcDoc={html} sandbox="" />}
  </Modal>;
}
