import {CHART_COLORS,type ChartData} from '../engine/analytics';
import type {ChartSpec} from '../engine/types';

export const xmlEscape=(text:string)=>text.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
const short=(t:string,n=22)=>t.length>n?t.slice(0,n-1)+'…':t;
const num=(n:number)=>Number.isFinite(n)?new Intl.NumberFormat('es-AR',{maximumSignificantDigits:5}).format(n):'';
/** SVG local sin scripts, recursos externos ni interpolación de HTML del documento. */
export function chartSvg(spec:ChartSpec,data:ChartData,dark=false):string {
  const W=720,H=420,L=76,R=24,T=55,B=90;
  const width=W-L-R,height=H-T-B;
  const bg=dark?'#000000':'#ffffff',fg=dark?'#e8e8e8':'#252525',grid=dark?'#33564b':'#dce3df';
  const parts:string[]=[
    `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" role="img" aria-label="${xmlEscape(spec.title)}">`,
    `<title>${xmlEscape(spec.title)}</title><rect width="${W}" height="${H}" fill="${bg}"/>`,
    `<g font-family="Arial, sans-serif" fill="${fg}"><text x="24" y="30" font-size="18" font-weight="bold">${xmlEscape(short(spec.title,70))}</text>`,
  ];
  const text=(x:number,y:number,t:string,anchor='middle',size=11)=>`<text x="${x}" y="${y}" text-anchor="${anchor}" font-size="${size}">${xmlEscape(t)}</text>`;
  if(spec.type==='pie') {
    const values=data.series[0].values;
    const scale=Math.max(1,...values.map(v=>Math.abs(v ?? 0)));
    const total=values.reduce<number>((s,v)=>s+(v ?? 0)/scale,0);
    if(total<=0) parts.push(text(360,200,'No hay valores positivos para graficar.'));
    else {
      const cx=250,cy=210,r=135;
      let angle=-Math.PI/2;
      values.forEach((v,i)=>{
        if(!v || v<=0) return;
        const fraction=(v/scale)/total,span=fraction*Math.PI*2,end=angle+span;
        const color=CHART_COLORS[i%CHART_COLORS.length];
        const title=`${data.labels[i]}: ${num(v)} (${num(fraction*100)}%)`;
        if(span>=Math.PI*2-1e-8) parts.push(`<circle cx="${cx}" cy="${cy}" r="${r}" fill="${color}"><title>${xmlEscape(title)}</title></circle>`);
        else parts.push(`<path d="M ${cx},${cy} L ${cx+r*Math.cos(angle)},${cy+r*Math.sin(angle)} A ${r},${r} 0 ${span>Math.PI?1:0},1 ${cx+r*Math.cos(end)},${cy+r*Math.sin(end)} Z" fill="${color}" stroke="${bg}"><title>${xmlEscape(title)}</title></path>`);
        angle=end;
      });
      data.labels.slice(0,12).forEach((label,i)=>{
        parts.push(`<rect x="425" y="${62+i*24}" width="12" height="12" fill="${CHART_COLORS[i%CHART_COLORS.length]}"/>`,
          text(445,73+i*24,`${short(label,23)}: ${num(values[i] ?? 0)}`,'start',12));
      });
      if(data.labels.length>12) parts.push(text(425,385,`… y ${data.labels.length-12} categorías más`,'start'));
    }
  } else {
    const ys=data.series.flatMap(s=>s.values.filter((v):v is number=>v!==null));
    const min=Math.min(0,...ys),max=Math.max(0,...ys);
    const low=min===max?min-1:min,high=min===max?max+1:max;
    const ysScale=Math.max(1,Math.abs(low),Math.abs(high));
    const y=(v:number)=>T+height-(v/ysScale-low/ysScale)/(high/ysScale-low/ysScale)*height;
    const xs=data.x.filter((v):v is number=>v!==null);
    const xmin=Math.min(...xs),xmax=Math.max(...xs);
    const xsScale=Math.max(1,Math.abs(xmin),Math.abs(xmax));
    const x=(i:number)=>spec.type==='scatter'
      ? L+((data.x[i] ?? xmin)/xsScale-xmin/xsScale)/(xmax===xmin?1:xmax/xsScale-xmin/xsScale)*width
      : L+(i+0.5)*width/Math.max(1,data.labels.length);
    for(let i=0;i<=5;i++) {
      const v=low*(1-i/5)+high*(i/5),py=y(v);
      parts.push(`<line x1="${L}" x2="${W-R}" y1="${py}" y2="${py}" stroke="${grid}"/>`,text(L-8,py+4,num(v),'end'));
    }
    parts.push(`<line x1="${L}" x2="${W-R}" y1="${y(0)}" y2="${y(0)}" stroke="${fg}"/>`);
    const labelStep=Math.max(1,Math.ceil(data.labels.length/8));
    data.labels.forEach((label,i)=>{
      if(spec.type!=='scatter' && i%labelStep===0) parts.push(text(x(i),T+height+18,short(label,14)));
    });
    if(spec.type==='scatter') for(let i=0;i<=5;i++) parts.push(text(L+width*i/5,T+height+18,num(xmin*(1-i/5)+xmax*(i/5))));
    data.series.forEach((s,si)=>{
      const color=CHART_COLORS[si%CHART_COLORS.length];
      let segment:string[]=[];
      const flush=()=>{if(segment.length) parts.push(`<polyline points="${segment.join(' ')}" fill="none" stroke="${color}" stroke-width="2"/>`);segment=[];};
      s.values.forEach((v,i)=>{
        if(v===null || (spec.type==='scatter' && data.x[i]===null)) {flush();return;}
        const px=x(i),py=y(v),title=xmlEscape(`${s.name} · ${data.labels[i]}: ${num(v)}`);
        if(spec.type==='column') {
          const group=width/Math.max(1,data.labels.length)*0.8,bw=group/data.series.length;
          parts.push(`<rect x="${px-group/2+si*bw}" y="${Math.min(py,y(0))}" width="${Math.max(0.2,bw-1)}" height="${Math.max(0.5,Math.abs(y(0)-py))}" fill="${color}"><title>${title}</title></rect>`);
        } else {
          if(spec.type==='line') segment.push(`${px},${py}`);
          parts.push(`<circle cx="${px}" cy="${py}" r="${spec.type==='scatter'?3:2}" fill="${color}"><title>${title}</title></circle>`);
        }
      });
      flush();
    });
    data.series.forEach((s,i)=>{
      const x=24+(i%4)*174,yy=H-42+Math.floor(i/4)*16;
      parts.push(`<rect x="${x}" y="${yy-9}" width="10" height="10" fill="${CHART_COLORS[i%CHART_COLORS.length]}"/>`,text(x+16,yy,short(s.name,20),'start'));
    });
  }
  parts.push('</g></svg>');
  return parts.join('');
}
