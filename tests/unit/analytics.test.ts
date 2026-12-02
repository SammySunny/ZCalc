import {describe,it,expect} from 'vitest';
import JSZip from 'jszip';
import {XMLValidator} from 'fast-xml-parser';
import {writeFileSync} from 'node:fs';
import {Workbook} from '../../src/engine/workbook';
import {chartData,pivotData} from '../../src/engine/analytics';
import {DEFAULT_PRINT,type ChartSpec,type PivotSpec} from '../../src/engine/types';
import {chartSvg} from '../../src/ui/chartSvg';
import {exportXlsx,importXlsx} from '../../src/io/xlsx';
import {buildPrintHtml} from '../../src/io/print';

function sample() {
  const wb=Workbook.empty();
  wb.paste('Región\tMes\tVenta\tUnidades\nNorte\tEnero\t10\t1\nNorte\tEnero\t30\t3\nNorte\tFebrero\t20\t2\nSur\tEnero\t100\t5\nSur\tFebrero\t-10\t1\n');
  return wb;
}
const pivot=():PivotSpec=>({sourceSheet:'Hoja1',range:{r1:0,c1:0,r2:5,c2:3},rowFields:[0],columnField:1,valueField:2,aggregate:'sum',visibleOnly:false});
const chart=(type:ChartSpec['type']='column'):ChartSpec=>({id:type,title:'Ventas <2026> & "Plan"',type,range:{r1:0,c1:1,r2:5,c2:3},header:true,visibleOnly:true});
const clean=(rows:(string|number|null)[][])=>rows.map(r=>r.map(v=>typeof v==='string'?v.replace(/^'/,''):v));

describe('tablas dinámicas',()=>{
  it('agrupa por filas/columnas y agrega totales de valores negativos',()=>{
    expect(clean(pivotData(sample(),pivot()).cells)).toEqual([
      ['Región','Enero','Febrero','Total general'],['Norte',40,20,60],['Sur',100,-10,90],['Total general',140,10,150],
    ]);
  });
  it('promedio total calculado desde registros y no desde promedios de grupos',()=>{
    const result=clean(pivotData(sample(),{...pivot(),aggregate:'average'}).cells);
    expect(result[1]).toEqual(['Norte',20,20,20]);
    expect(result.at(-1)?.at(-1)).toBe(30);
    expect(result.at(-1)?.[1]).toBeCloseTo(140/3);
  });
  it('recuento de texto, mínimos, máximos, filtros y grupos de varias filas',()=>{
    const wb=sample();
    expect(clean(pivotData(wb,{...pivot(),valueField:0,aggregate:'count'}).cells).at(-1)?.at(-1)).toBe(5);
    expect(clean(pivotData(wb,{...pivot(),aggregate:'min'}).cells).at(-1)?.at(-1)).toBe(-10);
    expect(clean(pivotData(wb,{...pivot(),aggregate:'max'}).cells).at(-1)?.at(-1)).toBe(100);
    const filtered=pivotData(wb,{...pivot(),columnField:null,filter:{col:0,value:'Norte'},rowFields:[0,1]});
    expect(filtered.sourceRows).toBe(3);
    expect(clean(filtered.cells)[1]).toEqual(['Norte','Enero',40]);
    wb.setHidden('row',1,2,true);
    expect(pivotData(wb,{...pivot(),visibleOnly:true}).sourceRows).toBe(3);
  });
  it('crea en hoja separada, actualiza, deshace y mantiene origen al renombrar/insertar',()=>{
    const wb=sample();wb.createPivot(pivot());
    expect(wb.meta.pivot).not.toBeNull();
    expect(wb.getValue(1,1)).toBe(40);
    wb.setActiveSheet(0);wb.setCellInput(1,2,'50');wb.renameSheet(0,'Origen');
    wb.insert('col',0,1);
    wb.setActiveSheet(1);
    expect(wb.meta.pivot).toMatchObject({sourceSheet:'Origen',rowFields:[1],columnField:2,valueField:3});
    wb.refreshPivot();
    expect(wb.getValue(1,1)).toBe(80);
    wb.undo();expect(wb.getValue(1,1)).toBe(40);
    wb.setActiveSheet(0);wb.remove('col',3,1);wb.setActiveSheet(1);
    expect(()=>wb.refreshPivot()).toThrow(/origen/i);
  });
  it('rechaza origen propio o inválido, evita inyección de fórmulas en rótulos',()=>{
    const wb=sample();wb.setCellInput(1,0,"'=1+1");
    wb.createPivot(pivot());
    expect(wb.getValue(1,0)).toBe('=1+1');
    expect(wb.hf.doesCellHaveFormula(wb.addr(1,0))).toBe(false);
    expect(()=>wb.refreshPivot({...pivot(),sourceSheet:wb.meta.name})).toThrow(/propia/);
    expect(()=>pivotData(wb,{...pivot(),rowFields:[]})).toThrow(/campos/);
    wb.setActiveSheet(0);wb.removeSheet(0);
    expect(()=>wb.refreshPivot()).toThrow(/origen/i);
  });
});

describe('gráficos',()=>{
  it('extrae varias series numéricas y respeta filtros/filas ocultas',()=>{
    const wb=sample();wb.setHidden('row',1,1,true);
    const d=chartData(wb,chart());
    expect(d.labels).toEqual(['Enero','Febrero','Enero','Febrero']);
    expect(d.series[0].name).toBe('Venta');
    expect(d.series[0].values).toEqual([30,20,100,-10]);
    const id=wb.saveChart({...chart(),id:undefined});wb.removeChart(id);
    expect(wb.meta.charts).toHaveLength(0);wb.undo();expect(wb.meta.charts).toHaveLength(1);
  });
  it('guardar/editar/eliminar e insertar filas integra el historial',()=>{
    const wb=sample();const c=chart();
    const id=wb.saveChart({...c,id:undefined});
    expect(wb.meta.charts).toHaveLength(1);
    wb.saveChart({...c,id,title:'Cambiado'});
    expect(wb.meta.charts[0].title).toBe('Cambiado');
    wb.undo();expect(wb.meta.charts[0].title).toBe(c.title);
    wb.insert('row',1,1);
    expect(wb.meta.charts[0].range.r2).toBe(6);
    wb.removeChart(id);expect(wb.meta.charts).toHaveLength(0);
    wb.undo();expect(wb.meta.charts).toHaveLength(1);
  });
  it('límites, torta negativa, dispersión numérica y SVG seguro',()=>{
    const wb=sample();
    expect(()=>chartData(wb,chart('pie'))).toThrow(/negativos/);
    expect(()=>chartData(wb,chart('scatter'))).toThrow(/primera columna/);
    expect(()=>chartData(wb,{...chart(),range:{r1:0,c1:0,r2:10001,c2:1}})).toThrow(/1000/);
    const svg=chartSvg(chart(),chartData(wb,chart()));
    expect(svg).toContain('Ventas &lt;2026&gt; &amp; &quot;Plan&quot;');
    expect(svg).not.toContain('NaN');
    expect(XMLValidator.validate(svg)).toBe(true);
    wb.setCellInput(1,2,'1e308');wb.setCellInput(2,2,'-1e308');
    expect(chartSvg(chart(),chartData(wb,chart()))).not.toMatch(/NaN|Infinity/);
  });
});

describe('interoperabilidad y configuración de impresión',()=>{
  it('guardar sigue funcionando después de vaciar los valores de un gráfico',async()=>{
    const wb=sample();wb.saveChart({...chart(),id:undefined});
    wb.clearContents({r1:1,c1:2,r2:5,c2:3});
    const back=Workbook.fromData(await importXlsx(await exportXlsx(wb)));
    expect(back.meta.charts).toHaveLength(1);
    expect(back.getValue(1,2)).toBeNull();
  });
  it('advierte al importar gráficos externos sin metadatos de ZCalc',async()=>{
    const wb=sample();wb.saveChart({...chart(),id:undefined});
    const zip=await JSZip.loadAsync(await exportXlsx(wb));
    zip.remove('customXml/zcalc-analysis.xml');
    const data=await importXlsx(await zip.generateAsync({type:'arraybuffer'}));
    expect(data.warnings?.[0]).toContain('Conservá el original');
  });
  it('no ejecuta texto de metadatos dañados ni impide abrir los datos',async()=>{
    const wb=sample();wb.saveChart({...chart(),id:undefined});
    const zip=await JSZip.loadAsync(await exportXlsx(wb));
    zip.file('customXml/zcalc-analysis.xml','<zcalc>no es JSON</zcalc>');
    const data=await importXlsx(await zip.generateAsync({type:'arraybuffer'}));
    expect(data.sheets[0].cells[1][0]).toBe('Norte');
    expect(data.sheets[0].charts).toBeUndefined();
  });
  it('xlsx con cuatro gráficos nativos, referencias, configuración y resumen reeditable',async()=>{
    const wb=sample();
    wb.setCellInput(5,2,'10');
    for(const type of ['column','line','pie','scatter'] as const) {
      const spec=chart(type);
      if(type==='scatter') spec.range={r1:0,c1:2,r2:5,c2:3};
      wb.saveChart({...spec,id:undefined});
    }
    wb.setPrintSettings({...DEFAULT_PRINT,orientation:'landscape',repeatHeader:true,area:{r1:0,c1:0,r2:5,c2:3}});
    wb.createPivot(pivot());
    const buf=await exportXlsx(wb),zip=await JSZip.loadAsync(buf);
    const files=Object.keys(zip.files).filter(n=>/^xl\/charts\/.*\.xml$/.test(n));
    expect(files).toHaveLength(4);
    for(const path of files) expect(XMLValidator.validate(await zip.file(path)!.async('string'))).toBe(true);
    expect(await zip.file(files[0])!.async('string')).toContain('Hoja1!$C$2:$C$6');
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('zcalcDrawing');
    const back=Workbook.fromData(await importXlsx(buf));
    expect(back.sheets[0].charts).toHaveLength(4);
    expect(back.sheets[0].print.orientation).toBe('landscape');
    back.setActiveSheet(1);expect(back.meta.pivot).toMatchObject(pivot());
    back.refreshPivot();expect(back.getValue(1,1)).toBe(40);
    if(process.env.ANALYSIS_FIXTURE) writeFileSync(process.env.ANALYSIS_FIXTURE,new Uint8Array(buf));
  });
  it('imprime selección, escala, encabezados, gráficos y papel horizontal',()=>{
    const wb=sample();wb.saveChart({...chart(),id:undefined});
    const html=buildPrintHtml(wb,{allSheets:false,title:'Prueba',grid:false,orientation:'landscape',paper:'A4',
      repeatHeader:true,charts:true,area:{r1:0,c1:1,r2:3,c2:3},fitWidth:true});
    expect(html).toContain('size:A4 landscape');
    expect(html).toContain('<thead>');
    expect(html).not.toContain('>Región<');
    expect(html).toContain('<figure><svg');
    expect(html).toContain('zoom:');
    expect(()=>buildPrintHtml(wb,{allSheets:false,title:'X',grid:false,area:{r1:0,c1:0,r2:1048575,c2:16383}})).not.toThrow();
  });
  it('imprimir un rango recortado no rompe combinaciones ni muestra filas ocultas',()=>{
    const wb=Workbook.empty();
    wb.setCellInput(0,0,'Título combinado');
    wb.selectRange({r1:0,c1:0,r2:2,c2:2});wb.mergeCells();
    wb.setHidden('row',0,0,true);wb.setHidden('col',0,0,true);
    const html=buildPrintHtml(wb,{allSheets:false,title:'X',grid:true,area:{r1:0,c1:0,r2:2,c2:2}});
    expect(html).toContain('rowspan="2" colspan="2"');
    expect(html).toContain('Título combinado');
  });
});
