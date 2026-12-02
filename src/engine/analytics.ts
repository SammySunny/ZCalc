import {DetailedCellError} from 'hyperformula';
import {colToName} from './address';
import {isRowHidden} from './sheetMeta';
import {MAX_COLS,MAX_ROWS,type ChartSpec,type PivotSpec,type Range} from './types';
import type {Workbook} from './workbook';

export const CHART_TYPES = {column:'Columnas',line:'Líneas',pie:'Torta',scatter:'Dispersión'};
export const PIVOT_AGGREGATES = {sum:'Suma',count:'Recuento',average:'Promedio',min:'Mínimo',max:'Máximo'};
export const CHART_COLORS=['#188754','#4472c4','#e07b39','#9662b5','#bf425c','#158a98','#94811b','#585b68'];
export function validRange(r:Range):boolean {
  return [r.r1,r.r2,r.c1,r.c2].every(Number.isInteger) && r.r1>=0 && r.c1>=0 &&
    r.r2>=r.r1 && r.c2>=r.c1 && r.r2<MAX_ROWS && r.c2<MAX_COLS;
}
export interface ChartData {
  labels:string[];
  x:(number|null)[];
  series:{name:string;col:number;values:(number|null)[]}[];
  rows:number[];
}

export function chartData(wb:Workbook,spec:ChartSpec,sheetIndex=wb.active,validateValues=true):ChartData {
  const r=spec.range;
  if(!validRange(r) || r.c2<=r.c1) throw new Error('Seleccioná al menos dos columnas: categorías y valores.');
  const first=r.r1+(spec.header?1:0);
  if(first>r.r2 || r.r2-first+1>1000 || r.c2-r.c1>12) throw new Error('El gráfico admite de 1 a 1000 filas y hasta 12 series.');
  const meta=wb.sheets[sheetIndex];
  const rows:number[]=[];
  for(let row=first;row<=r.r2;row++) if(!spec.visibleOnly || !isRowHidden(meta,row)) rows.push(row);
  const number=(row:number,col:number)=>{
    const v=wb.getValue(row,col,sheetIndex);
    return typeof v==='number' && Number.isFinite(v)?v:null;
  };
  const labels=rows.map(row=>wb.getDisplay(row,r.c1,sheetIndex).text);
  const series:ChartData['series']=[];
  for(let col=r.c1+1;col<=r.c2;col++) {
    if(spec.visibleOnly && meta.hiddenCols.has(col)) continue;
    series.push({col,name:spec.header?wb.getDisplay(r.r1,col,sheetIndex).text || colToName(col):colToName(col),
      values:rows.map(row=>number(row,col))});
  }
  if(!series.length || (validateValues && !series.some(s=>s.values.some(v=>v!==null)))) throw new Error('El rango no contiene valores numéricos para graficar.');
  if(validateValues && spec.type==='pie' && series[0].values.some(v=>v!==null && v<0)) throw new Error('El gráfico de torta no admite valores negativos.');
  const x=rows.map(row=>number(row,r.c1));
  if(validateValues && spec.type==='scatter' && !x.some(v=>v!==null)) throw new Error('Dispersión requiere números en la primera columna (eje X).');
  return {labels,x,series:spec.type==='pie'?series.slice(0,1):series,rows};
}

interface Acc {sum:number; n:number; count:number; min:number; max:number}
const empty=():Acc=>({sum:0,n:0,count:0,min:Infinity,max:-Infinity});
function add(acc:Acc,value:unknown) {
  if(value===null || value==='' || value instanceof DetailedCellError) return;
  acc.count++;
  if(typeof value==='number' && Number.isFinite(value)) {
    acc.sum+=value;acc.n++;acc.min=Math.min(acc.min,value);acc.max=Math.max(acc.max,value);
  }
}
function result(acc:Acc|undefined,type:PivotSpec['aggregate']):number|null {
  if(!acc) return type==='sum' || type==='count'?0:null;
  if(type==='count') return acc.count;
  if(type==='sum') {
    if(!Number.isFinite(acc.sum)) throw new Error('El total supera el límite numérico. Reducí los valores o el rango.');
    return acc.sum;
  }
  if(!acc.n) return null;
  const value=type==='average'?acc.sum/acc.n:type==='min'?acc.min:acc.max;
  if(!Number.isFinite(value)) throw new Error('El resultado supera el límite numérico. Reducí los valores o el rango.');
  return value;
}
const literal=(text:string)=>`'${text}`;
const collator=new Intl.Collator('es',{numeric:true,sensitivity:'base'});
export interface PivotResult {cells:(string|number|null)[][];sourceRows:number}

export function pivotData(wb:Workbook,spec:PivotSpec):PivotResult {
  const index=wb.sheets.findIndex(s=>s.name===spec.sourceSheet);
  if(index<0 || spec.invalid) throw new Error('El origen cambió o ya no existe. Revisá los campos y el rango antes de actualizar.');
  const r=spec.range;
  const fields=[...spec.rowFields,spec.valueField,...(spec.columnField===null?[]:[spec.columnField]),...(spec.filter?[spec.filter.col]:[])];
  if(!validRange(r) || r.r2<=r.r1 || !spec.rowFields.length || spec.rowFields.length>3 ||
      fields.some(c=>!Number.isInteger(c) || c<r.c1 || c>r.c2) || new Set(spec.rowFields).size!==spec.rowFields.length ||
      !Object.hasOwn(PIVOT_AGGREGATES,spec.aggregate)) throw new Error('Revisá el rango y los campos de la tabla dinámica.');
  if((r.r2-r.r1)*(r.c2-r.c1+1)>500000) throw new Error('La tabla dinámica admite hasta 500.000 celdas de origen.');
  const rowLabels=new Map<string,string[]>();
  const columns=new Set<string>();
  const buckets=new Map<string,Map<string,Acc>>();
  const rowTotals=new Map<string,Acc>();
  const colTotals=new Map<string,Acc>();
  const total=empty();
  let sourceRows=0;
  const label=(row:number,col:number)=>wb.getDisplay(row,col,index).text || '(Vacío)';
  for(let row=r.r1+1;row<=r.r2;row++) {
    if(spec.visibleOnly && isRowHidden(wb.sheets[index],row)) continue;
    if(spec.filter && wb.getDisplay(row,spec.filter.col,index).text!==spec.filter.value) continue;
    if(fields.every(c=>wb.isEmpty(row,c,index))) continue;
    const labels=spec.rowFields.map(c=>label(row,c));
    // Tipo y valor separan números de textos que se ven iguales.
    const key=JSON.stringify(spec.rowFields.map(c=>{const v=wb.getValue(row,c,index);return [typeof v,String(v ?? '')];}));
    const column=spec.columnField===null?'':label(row,spec.columnField);
    rowLabels.set(key,labels);columns.add(column);
    if(rowLabels.size>10000 || columns.size>200 || (rowLabels.size+2)*(columns.size+spec.rowFields.length+1)>100000)
      throw new Error('El resultado excede 10.000 grupos, 200 columnas o 100.000 celdas. Reducí el origen o usá un filtro.');
    const group=buckets.get(key) ?? new Map<string,Acc>();
    const bucket=group.get(column) ?? empty();
    const rt=rowTotals.get(key) ?? empty();
    const ct=colTotals.get(column) ?? empty();
    const v=wb.getValue(row,spec.valueField,index);
    [bucket,rt,ct,total].forEach(a=>add(a,v));
    group.set(column,bucket);buckets.set(key,group);rowTotals.set(key,rt);colTotals.set(column,ct);
    sourceRows++;
  }
  const cs=[...columns].sort(collator.compare);
  if(!cs.length && spec.columnField===null) cs.push('');
  const rs=[...rowLabels.keys()].sort((a,b)=>{
    const x=rowLabels.get(a)!;const y=rowLabels.get(b)!;
    for(let i=0;i<x.length;i++) {const n=collator.compare(x[i],y[i]);if(n) return n;}
    return 0;
  });
  const metric=`${PIVOT_AGGREGATES[spec.aggregate]} de ${wb.getDisplay(r.r1,spec.valueField,index).text || colToName(spec.valueField)}`;
  const headers=spec.rowFields.map(c=>literal(wb.getDisplay(r.r1,c,index).text || colToName(c)));
  const cells:PivotResult['cells']=[
    [...headers,...cs.map(c=>literal(c || metric)),...(spec.columnField===null?[]:[literal('Total general')])],
  ];
  for(const key of rs) cells.push([
    ...rowLabels.get(key)!.map(literal),
    ...cs.map(c=>result(buckets.get(key)?.get(c),spec.aggregate)),
    ...(spec.columnField===null?[]:[result(rowTotals.get(key),spec.aggregate)]),
  ]);
  cells.push([literal('Total general'),...spec.rowFields.slice(1).map(()=>null),...cs.map(c=>result(colTotals.get(c),spec.aggregate)),
    ...(spec.columnField===null?[]:[result(total,spec.aggregate)])]);
  return {cells,sourceRows};
}
