import type JSZip from 'jszip';
import {XMLParser} from 'fast-xml-parser';
import {chartData,validRange} from '../engine/analytics';
import {absRangeName,quoteSheetName} from '../engine/address';
import {CHART_COLORS} from '../engine/analytics';
import {DEFAULT_PRINT,type ChartSpec,type PivotSpec,type PrintSettings} from '../engine/types';
import type {Workbook,WorkbookData} from '../engine/workbook';
import {xmlEscape as esc} from '../ui/chartSvg';
import {worksheetPaths} from './filterXml';

const chartNS='http://schemas.openxmlformats.org/drawingml/2006/chart';
const drawingNS='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const relNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const parser=new XMLParser({ignoreAttributes:false,parseTagValue:false,trimValues:false});
const header='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const part='customXml/zcalc-analysis.xml';

function relation(xml:string|null,id:string,type:string,target:string):string {
  const start=xml ?? `${header}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  return start.replace('</Relationships>',`<Relationship Id="${id}" Type="${relNS}/${type}" Target="${esc(target)}"/></Relationships>`);
}
function contentType(xml:string,path:string,type:string):string {
  return xml.replace('</Types>',`<Override PartName="/${path}" ContentType="${type}"/></Types>`);
}
const rangeRef=(sheet:string,col:number,first:number,last:number)=>`${quoteSheetName(sheet)}!${absRangeName({r1:first,r2:last,c1:col,c2:col})}`;
const cache=(values:(string|number|null)[],numeric:boolean)=>`<c:${numeric?'numCache':'strCache'}>${numeric?'<c:formatCode>General</c:formatCode>':''}<c:ptCount val="${values.length}"/>${values.map((v,i)=>v===null?'':`<c:pt idx="${i}"><c:v>${esc(String(v))}</c:v></c:pt>`).join('')}</c:${numeric?'numCache':'strCache'}>`;
const ref=(formula:string,values:(string|number|null)[],numeric:boolean)=>`<c:${numeric?'numRef':'strRef'}><c:f>${esc(formula)}</c:f>${cache(values,numeric)}</c:${numeric?'numRef':'strRef'}>`;

function chartXml(wb:Workbook,index:number,spec:ChartSpec):string {
  const data=chartData(wb,{...spec,visibleOnly:false},index,false),sheet=wb.sheets[index].name;
  const first=spec.range.r1+(spec.header?1:0),last=spec.range.r2;
  const ser=data.series.map((s,i)=>{
    const color=CHART_COLORS[i%CHART_COLORS.length].slice(1);
    const tx=spec.header?ref(rangeRef(sheet,s.col,spec.range.r1,spec.range.r1),[s.name],false):`<c:v>${esc(s.name)}</c:v>`;
    const sp=spec.type==='line'
      ? `<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln></c:spPr>`
      : spec.type==='scatter'?'<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
      : spec.type==='pie'?'':`<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`;
    const marker=spec.type==='scatter' || spec.type==='line'?'<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>':'';
    const values=ref(rangeRef(sheet,s.col,first,last),s.values,true);
    const categories=ref(rangeRef(sheet,spec.range.c1,first,last),spec.type==='scatter'?data.x:data.labels,spec.type==='scatter');
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${tx}</c:tx>${sp}${marker}${spec.type==='scatter'
      ? `<c:xVal>${categories}</c:xVal><c:yVal>${values}</c:yVal>`
      : `<c:cat>${categories}</c:cat><c:val>${values}</c:val>`}</c:ser>`;
  }).join('');
  const axes=spec.type==='pie'?'':`<c:axId val="10001"/><c:axId val="10002"/>`;
  let plot:string;
  if(spec.type==='column') plot=`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:gapWidth val="120"/>${axes}</c:barChart>`;
  else if(spec.type==='line') plot=`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}${axes}</c:lineChart>`;
  else if(spec.type==='scatter') plot=`<c:scatterChart><c:scatterStyle val="marker"/><c:varyColors val="0"/>${ser}${axes}</c:scatterChart>`;
  else plot=`<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="270"/></c:pieChart>`;
  const axis=(x:boolean)=>{
    const tag=x && spec.type!=='scatter'?'catAx':'valAx';
    return `<c:${tag}><c:axId val="${x?10001:10002}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${x?'b':'l'}"/>${x?'':'<c:majorGridlines/>'}<c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/><c:crossAx val="${x?10002:10001}"/><c:crosses val="autoZero"/>${tag==='catAx'?'<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>':'<c:crossBetween val="between"/>'}</c:${tag}>`;
  };
  return `${header}<c:chartSpace xmlns:c="${chartNS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${relNS}">
    <c:date1904 val="0"/><c:lang val="es-AR"/><c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="es-AR"/><a:t>${esc(spec.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>
    <c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}${spec.type==='pie'?'':axis(true)+axis(false)}</c:plotArea>
    <c:legend><c:legendPos val="b"/><c:layout/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="${spec.visibleOnly?1:0}"/><c:dispBlanksAs val="gap"/><c:showDLblsOverMax val="0"/>
    </c:chart></c:chartSpace>`;
}

export async function exportAnalysis(zip:JSZip,wb:Workbook):Promise<void> {
  const paths=await worksheetPaths(zip);
  let types=await zip.file('[Content_Types].xml')!.async('string');
  let chartNumber=0,drawingNumber=0;
  for(const [index,meta] of wb.sheets.entries()) {
    if(!meta.charts.length) continue;
    const path=paths.get(meta.name)!;
    const relPath=path.replace(/\/([^/]+)$/,'/_rels/$1.rels');
    const drawing=`xl/drawings/zcalcDrawing${++drawingNumber}.xml`;
    let drawingRels:string|null=null;
    const anchors:string[]=[];
    for(const [i,spec] of meta.charts.entries()) {
      const chart=`xl/charts/zcalcChart${++chartNumber}.xml`;
      zip.file(chart,chartXml(wb,index,spec));
      types=contentType(types,chart,'application/vnd.openxmlformats-officedocument.drawingml.chart+xml');
      drawingRels=relation(drawingRels,`rId${i+1}`,'chart',`../charts/zcalcChart${chartNumber}.xml`);
      anchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${Math.min(1048000,wb.usedSize(index).rows+2+i*22)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
        <xdr:ext cx="6858000" cy="4000500"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i+1}" name="${esc(spec.title)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
        <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${chartNS}"><c:chart xmlns:c="${chartNS}" xmlns:r="${relNS}" r:id="rId${i+1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`);
    }
    zip.file(drawing,`${header}<xdr:wsDr xmlns:xdr="${drawingNS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchors.join('')}</xdr:wsDr>`);
    zip.file(`xl/drawings/_rels/zcalcDrawing${drawingNumber}.xml.rels`,drawingRels!);
    types=contentType(types,drawing,'application/vnd.openxmlformats-officedocument.drawingml.drawing+xml');
    const old=await zip.file(relPath)?.async('string') ?? null;
    zip.file(relPath,relation(old,'zcalcDrawing','drawing',`../drawings/zcalcDrawing${drawingNumber}.xml`));
    const xml=await zip.file(path)!.async('string');
    const element=`<drawing xmlns:r="${relNS}" r:id="zcalcDrawing"/>`;
    // drawing precede legacyDrawing y tableParts, pero sigue a las opciones de impresión.
    const next=xml.search(/<(?:legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/);
    const at=next<0?xml.lastIndexOf('</worksheet>'):next;
    zip.file(path,xml.slice(0,at)+element+xml.slice(at));
  }
  const metadata={version:1,sheets:wb.sheets.map(s=>({name:s.name,charts:s.charts,pivot:s.pivot,print:s.print}))};
  zip.file(part,`${header}<zcalc xmlns="urn:zcalc:analysis:v1">${esc(JSON.stringify(metadata))}</zcalc>`);
  types=contentType(types,part,'application/xml');
  const relPath='xl/_rels/workbook.xml.rels';
  zip.file(relPath,relation(await zip.file(relPath)?.async('string') ?? null,'zcalcAnalysis','customXml','../customXml/zcalc-analysis.xml'));
  zip.file('[Content_Types].xml',types);
}

/** Los metadatos son entrada no confiable: copiar solo campos conocidos y limitar tamaños. */
export async function importAnalysis(zip:JSZip,data:WorkbookData):Promise<void> {
  const entry=zip.file(part);
  if(!entry) return;
  try {
    const xml=await entry.async('string');
    if(xml.length>1024*1024 || /<!DOCTYPE/i.test(xml)) return;
    const node=parser.parse(xml).zcalc;
    const parsed=JSON.parse(typeof node==='string'?node:node['#text']);
    if(parsed?.version!==1 || !Array.isArray(parsed.sheets)) return;
    for(const sheet of data.sheets) {
      const meta=parsed.sheets.find((s:{name?:unknown})=>s?.name===sheet.name);
      if(!meta) continue;
      sheet.charts=Array.isArray(meta.charts)?meta.charts.slice(0,20).flatMap((c:ChartSpec)=>{
        if(!c || !['column','line','pie','scatter'].includes(c.type) || !c.range || !validRange(c.range) ||
          typeof c.id!=='string' || typeof c.title!=='string' || c.range.r2-c.range.r1>1000 || c.range.c2-c.range.c1>12) return [];
        return [{id:c.id.slice(0,100),title:c.title.slice(0,120),range:c.range,type:c.type,header:!!c.header,visibleOnly:!!c.visibleOnly}];
      }):[];
      const p=meta.pivot as PivotSpec;
      if(p && typeof p.sourceSheet==='string' && p.range && validRange(p.range) && Array.isArray(p.rowFields) &&
        p.rowFields.length>0 && p.rowFields.length<=3 && p.rowFields.every(Number.isInteger) &&
        Number.isInteger(p.valueField) && (p.columnField===null || Number.isInteger(p.columnField)) &&
        ['sum','count','average','min','max'].includes(p.aggregate)) {
        sheet.pivot={sourceSheet:p.sourceSheet.slice(0,31),range:p.range,rowFields:p.rowFields,columnField:p.columnField,
          valueField:p.valueField,aggregate:p.aggregate,visibleOnly:!!p.visibleOnly,invalid:!!p.invalid,
          filter:p.filter && Number.isInteger(p.filter.col) && typeof p.filter.value==='string'?{col:p.filter.col,value:p.filter.value.slice(0,32767)}:undefined};
      }
      const print=meta.print as PrintSettings;
      if(print && ['A4','Letter'].includes(print.paper) && ['portrait','landscape'].includes(print.orientation)) {
        sheet.print={...DEFAULT_PRINT,paper:print.paper,orientation:print.orientation,fitWidth:!!print.fitWidth,
          grid:!!print.grid,repeatHeader:!!print.repeatHeader,charts:!!print.charts,area:print.area && validRange(print.area)?print.area:null};
      }
    }
  } catch { /* Metadatos ajenos o dañados no impiden abrir los datos del libro. */ }
}
