import {openDB,type DBSchema} from 'idb';

interface Inbox extends DBSchema {
  shares: {key:string;value:{id:string;createdAt:number;files:File[]}};
}
const TTL=60*60*1000;

/** Extraer una sola vez el envío identificado en la URL, sin restaurar borradores de otras sesiones. */
export async function takeSharedFiles(id:string):Promise<File[] | null> {
  if(!/^[a-f0-9-]{36}$/i.test(id)) return null;
  const db=await openDB<Inbox>('zcalc-share-inbox',1,{
    upgrade(d){d.createObjectStore('shares',{keyPath:'id'});},
  });
  try {
    const tx=db.transaction('shares','readwrite');
    const item=await tx.store.get(id);
    await tx.store.delete(id);
    await tx.done;
    if(!item || item.createdAt<Date.now()-TTL) return null;
    return item.files;
  } finally {db.close();}
}

export const SHARE_ERRORS:Record<string,string>={
  empty:'No se recibió ningún archivo. Desde el gestor de archivos, usá Compartir → ZCalc.',
  type:'El envío contiene un tipo de archivo no admitido. Usá .xls, .xlsx, .ods, .csv, .tsv o .txt.',
  size:'El envío excede el límite: hasta 10 archivos, 20 MB por archivo y 50 MB en total.',
  storage:'No se pudo recibir el archivo compartido. Revisá el espacio disponible y volvé a compartirlo.',
  origin:'Se rechazó un envío desde otro sitio web.',
  expired:'El archivo compartido ya se abrió o su envío venció. Volvé a compartirlo.',
};
