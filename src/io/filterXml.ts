import { XMLBuilder, XMLParser } from 'fast-xml-parser';
import type JSZip from 'jszip';
import { cellName } from '../engine/address';
import type { AutoFilter, FilterCriterion, FilterOp } from '../engine/types';

// ExcelJS conserva el rango de autofiltro, pero descarta sus criterios.
// Se lee/escribe únicamente este fragmento OOXML, sin reconstruir el resto de la hoja.
const parser = new XMLParser({ignoreAttributes:false, removeNSPrefix:true, parseTagValue:false, trimValues:false});
const builder = new XMLBuilder({ignoreAttributes:false, suppressEmptyNode:true});
const fragment = /<(?:\w+:)?autoFilter\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?autoFilter>)/;
const array = <T,>(v: T | T[] | undefined): T[] => v === undefined ? [] : Array.isArray(v) ? v : [v];
const operators = new Set<FilterOp>(['equal','notEqual','greaterThan','greaterThanOrEqual','lessThan','lessThanOrEqual']);
const escapeWildcard = (s: string) => s.replace(/~/g,'~~').replace(/\*/g,'~*').replace(/\?/g,'~?');
const unescapeWildcard = (s: string) => s.replace(/~([~*?])/g,'$1');

export async function worksheetPaths(zip: JSZip): Promise<Map<string,string>> {
  const workbook=await zip.file('xl/workbook.xml')?.async('string');
  const relations=await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if(!workbook || !relations) return new Map();
  const wb=parser.parse(workbook);
  const rel=parser.parse(relations);
  const targets=new Map(array<{ '@_Id':string; '@_Target':string; '@_TargetMode'?:string }>(rel.Relationships.Relationship)
    .filter(r=>r['@_TargetMode']!=='External').map(r=>[r['@_Id'],r['@_Target']]));
  const paths=new Map<string,string>();
  for(const s of array<{ '@_name':string; '@_id':string }>(wb.workbook.sheets.sheet)) {
    const target=targets.get(s['@_id']);
    if(!target) continue;
    const path=target.startsWith('/')?target.slice(1):`xl/${target}`;
    const normalized: string[]=[];
    for(const p of path.split('/')) { if(p==='..') normalized.pop(); else if(p && p!=='.') normalized.push(p); }
    paths.set(s['@_name'],normalized.join('/'));
  }
  return paths;
}

export function readFilterCriteria(xml: string, startCol: number, toDisplay: (col: number, raw: string) => string): Record<number,FilterCriterion> {
  const match=xml.match(fragment);
  if(!match) return {};
  if (/<!DOCTYPE/i.test(match[0])) throw new Error('DTD no permitido.');
  const root=parser.parse(match[0]).autoFilter as {filterColumn?: Column | Column[]};
  interface Custom { '@_operator'?: string; '@_val': string }
  interface Column {
    '@_colId': string;
    filters?: { '@_blank'?: string; filter?: {'@_val':string} | {'@_val':string}[] };
    customFilters?: { '@_and'?: string; customFilter?: Custom | Custom[] };
  }
  const out: Record<number,FilterCriterion>={};
  for(const fc of array(root.filterColumn)) {
    const col=startCol+Number(fc['@_colId']);
    if(!Number.isInteger(col)) continue;
    if(fc.filters) {
      const values=array(fc.filters.filter).map(v => toDisplay(col,String(v['@_val'])));
      if(fc.filters['@_blank']==='1') values.push('');
      out[col]={values};
    } else if(fc.customFilters) {
      const fs=array(fc.customFilters.customFilter);
      if(fs.length===2 && fc.customFilters['@_and']==='1' && fs[0]['@_operator']==='greaterThanOrEqual' && fs[1]['@_operator']==='lessThanOrEqual') {
        out[col]={condition:{op:'between',value1:String(fs[0]['@_val']),value2:String(fs[1]['@_val'])}};
      } else if(fs.length===1) {
        let op=(fs[0]['@_operator'] ?? 'equal') as FilterOp;
        let value=String(fs[0]['@_val']);
        // Los patrones generados aquí usan comodines solamente en los extremos.
        const leading=value.startsWith('*');
        const trailing=value.endsWith('*') && !value.endsWith('~*');
        if(op==='equal' || op==='notEqual') {
          if(leading && trailing) { value=value.slice(1,-1); op=op==='equal'?'contains':'notContains'; }
          else if(op==='equal' && leading) { value=value.slice(1); op='endsWith'; }
          else if(op==='equal' && trailing) { value=value.slice(0,-1); op='beginsWith'; }
        }
        if(operators.has(op) || ['contains','notContains','beginsWith','endsWith'].includes(op))
          out[col]={condition:{op,value1:unescapeWildcard(value)}};
      }
    }
  }
  return out;
}

export function writeFilterCriteria(xml: string, f: AutoFilter, toRaw: (col:number,display:string) => string): string {
  const filterColumn=Object.entries(f.criteria).map(([key,crit]) => {
    const col=Number(key);
    const base={'@_colId':col-f.range.c1};
    if(crit.values) return {...base,filters:{
      ...(crit.values.includes('') ? {'@_blank':'1'} : {}),
      filter:crit.values.filter(v=>v!=='').map(v=>({'@_val':toRaw(col,v)})),
    }};
    if(!crit.condition) return base;
    const {op,value1,value2}=crit.condition;
    if(op==='between') return {...base,customFilters:{'@_and':'1',customFilter:[
      {'@_operator':'greaterThanOrEqual','@_val':toRaw(col,value1)},
      {'@_operator':'lessThanOrEqual','@_val':toRaw(col,value2 ?? '')},
    ]}};
    let operator:string=op;
    let value=toRaw(col,value1);
    if(op==='equal' || op==='notEqual') value=escapeWildcard(value);
    if(['contains','notContains','beginsWith','endsWith'].includes(op)) {
      const literal=escapeWildcard(value1);
      value=op==='beginsWith'?`${literal}*`:op==='endsWith'?`*${literal}`:`*${literal}*`;
      operator=op==='notContains'?'notEqual':'equal';
    }
    return {...base,customFilters:{customFilter:{'@_operator':operator,'@_val':value}}};
  });
  const ref=`${cellName(f.range.r1,f.range.c1)}:${cellName(f.range.r2,f.range.c2)}`;
  const replacement=builder.build({autoFilter:{'@_ref':ref,filterColumn}});
  if(!fragment.test(xml)) throw new Error('No se encontró el autofiltro exportado.');
  return xml.replace(fragment,()=>replacement);
}
