import '@fontsource/carlito/latin-400.css';
import '@fontsource/carlito/latin-400-italic.css';
import '@fontsource/carlito/latin-700.css';
import '@fontsource/carlito/latin-700-italic.css';
import '@fontsource/caladea/latin-400.css';
import '@fontsource/caladea/latin-400-italic.css';
import '@fontsource/caladea/latin-700.css';
import '@fontsource/caladea/latin-700-italic.css';
import '@fontsource/arimo/latin-400.css';
import '@fontsource/arimo/latin-400-italic.css';
import '@fontsource/arimo/latin-700.css';
import '@fontsource/arimo/latin-700-italic.css';
import '@fontsource/tinos/latin-400.css';
import '@fontsource/tinos/latin-400-italic.css';
import '@fontsource/tinos/latin-700.css';
import '@fontsource/tinos/latin-700-italic.css';
import '@fontsource/cousine/latin-400.css';
import '@fontsource/cousine/latin-400-italic.css';
import '@fontsource/cousine/latin-700.css';
import '@fontsource/cousine/latin-700-italic.css';
import '@fontsource/comic-neue/latin-400.css';
import '@fontsource/comic-neue/latin-400-italic.css';
import '@fontsource/comic-neue/latin-700.css';
import '@fontsource/comic-neue/latin-700-italic.css';
import '@fontsource/roboto/latin-400.css';
import '@fontsource/roboto/latin-400-italic.css';
import '@fontsource/roboto/latin-700.css';
import '@fontsource/roboto/latin-700-italic.css';
import '@fontsource/gelasio/latin-400.css';
import '@fontsource/gelasio/latin-400-italic.css';
import '@fontsource/gelasio/latin-700.css';
import '@fontsource/gelasio/latin-700-italic.css';

export const BUNDLED_FONTS = ['Carlito','Caladea','Arimo','Tinos','Cousine','Comic Neue','Roboto','Gelasio'];

/** Se conserva el nombre original en los documentos; nunca se redistribuyen fuentes propietarias. */
const ALTERNATIVES: Record<string,string> = {
  Calibri:'Carlito', Cambria:'Caladea', Arial:'Arimo', 'Times New Roman':'Tinos',
  'Courier New':'Cousine', Consolas:'Cousine', 'Comic Sans MS':'Comic Neue',
  Georgia:'Gelasio', 'Segoe UI':'Roboto', Tahoma:'Roboto', 'Trebuchet MS':'Roboto', Verdana:'Roboto',
  'Liberation Sans':'Arimo', 'Liberation Serif':'Tinos', 'DejaVu Sans':'Arimo',
};
const quote=(name:string) => `"${name.replace(/[\r\n\f]/g,' ').replace(/\\/g,'\\\\').replace(/"/g,'\\"')}"`;

export function fontStack(family: string): string {
  const fallback=ALTERNATIVES[family] ?? (BUNDLED_FONTS.includes(family)?family:'Carlito');
  const generic=['Caladea','Tinos','Gelasio'].includes(fallback)?'serif':fallback==='Cousine'?'monospace':'sans-serif';
  return [...new Set([family,fallback])].map(quote).join(', ')+`, ${generic}`;
}

const available=new Map<string,boolean>();
/** FontFaceSet.check también devuelve true para familias inexistentes; contrastamos sus métricas. */
export function isFontAvailable(family:string):boolean {
  if(BUNDLED_FONTS.includes(family)) return true;
  if(available.has(family)) return available.get(family)!;
  if(typeof document==='undefined') return false;
  const ctx=document.createElement('canvas').getContext('2d');
  if(!ctx) return false;
  const sample='Wim áñÉ 0123456789 mmmmmllllWWWW';
  const found=['monospace','serif','sans-serif'].some(base=>{
    ctx.font=`32px ${base}`;
    const width=ctx.measureText(sample).width;
    ctx.font=`32px ${quote(family)}, ${base}`;
    return Math.abs(ctx.measureText(sample).width-width)>0.01;
  });
  available.set(family,found);
  return found;
}

export function fontLabel(family:string):string {
  return isFontAvailable(family)?family:`${family} (alternativa: ${ALTERNATIVES[family] ?? 'Carlito'})`;
}

/** Carga antes del primer dibujo: Canvas no se redibuja por sí solo al terminar una descarga. */
export async function loadFonts():Promise<void> {
  await Promise.all(BUNDLED_FONTS.flatMap(family=>
    ['normal','italic'].flatMap(style=>[400,700].map(weight=>
      document.fonts.load(`${style} ${weight} 16px ${quote(family)}`),
    )),
  ));
  await document.fonts.ready;
}
