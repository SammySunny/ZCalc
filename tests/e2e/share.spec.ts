import {expect,test,type Page} from '@playwright/test';
import * as XLSX from 'xlsx';

async function ready(page:Page) {
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.evaluate(async()=>navigator.serviceWorker.ready);
  await expect.poll(()=>page.evaluate(()=>!!navigator.serviceWorker.controller)).toBe(true);
}
async function share(page:Page, files:Array<{name:string;content:string;type?:string}>) {
  return page.evaluate(async files=>{
    const form=new FormData();
    form.append('title','Archivo compartido');
    for(const file of files) form.append('spreadsheets',new File([file.content],file.name,{type:file.type ?? 'text/csv'}));
    const response=await fetch(new URL('share-target',location.href),{method:'POST',body:form});
    return response.url;
  },files);
}

test('manifiesto anuncia Compartir y recibe CSV mediante POST local del service worker',async({page})=>{
  await ready(page);
  const manifest=await page.evaluate(async()=>fetch(document.querySelector('link[rel=manifest]')!.getAttribute('href')!).then(r=>r.json()));
  expect(manifest.share_target).toMatchObject({method:'POST',enctype:'multipart/form-data',params:{files:[{name:'spreadsheets'}]}});
  const target=await share(page,[{name:'compartido.csv',content:'Producto,Precio\nCafé,12'}]);
  expect(target).toContain('?share=');
  await page.goto(target);
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc?.getValue(1,0))).toBe('Café');
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(1,1))).toBe(12);
  await expect(page).not.toHaveURL(/share=/);
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
});

test('archivos compartidos funcionan sin conexión y no exponen archivos a la red',async({page,context})=>{
  await ready(page);
  await context.setOffline(true);
  const navigated=page.waitForEvent('load');
  await page.evaluate(()=>{
    const form=document.createElement('form');
    form.method='POST';form.action='/share-target';form.enctype='multipart/form-data';
    const input=document.createElement('input');input.type='file';input.name='spreadsheets';
    const transfer=new DataTransfer();
    transfer.items.add(new File(['A\tB\n1\t2'],'offline.tsv',{type:'text/tab-separated-values'}));
    input.files=transfer.files;
    form.append(input);document.body.append(form);form.submit();
  });
  await navigated;
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc?.getValue(1,1))).toBe(2);
});

test('varios archivos quedan en cola y cancelar no reemplaza trabajo sin guardar',async({page})=>{
  await page.addInitScript(()=>{
    Object.defineProperty(window,'launchQueue',{configurable:true,value:{
      setConsumer(fn:unknown){(window as any).__launchConsumer=fn;},
    }});
  });
  await ready(page);
  await page.keyboard.type('No perder');
  await page.keyboard.press('Enter');
  const target=await share(page,[
    {name:'primero.csv',content:'Primero,10'},
    {name:'segundo.csv',content:'Segundo,20'},
  ]);
  await page.evaluate(url=>(window as any).__launchConsumer({files:[],targetURL:url}),target);
  const dialog=page.getByRole('dialog',{name:'Archivos compartidos',exact:true});
  await expect(dialog).toBeVisible();
  await dialog.getByRole('button',{name:/primero.csv/}).click();
  await page.getByRole('button',{name:'Cancelar',exact:true}).click();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('No perder');
  await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await page.getByRole('menuitem',{name:/Archivos compartidos/}).click();
  await page.getByRole('dialog').getByRole('button',{name:/segundo.csv/}).click();
  await page.getByRole('button',{name:'Descartar y continuar'}).click();
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('Segundo');
});

test('rechaza tipos ajenos y envíos vacíos; un envío se consume una sola vez',async({page})=>{
  await ready(page);
  expect(await share(page,[{name:'no.exe',content:'no'}])).toContain('share-error=type');
  expect(await share(page,[])).toContain('share-error=empty');
  const tooMany=Array.from({length:11},(_,i)=>({name:`${i}.csv`,content:'x'}));
  expect(await share(page,tooMany)).toContain('share-error=size');
  const url=await share(page,[{name:'uno.csv',content:'Una vez'}]);
  await page.goto(url);
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc?.getValue(0,0))).toBe('Una vez');
  await page.goto(url);
  await expect(page.locator('.toast.error')).toContainText('ya se abrió');
});

test('la integración Linux se puede descargar para ejecutarla solo con autorización del usuario',async({page})=>{
  await ready(page);
  const response=await page.request.get('/linux/install-zcalc.py');
  expect(response.ok()).toBe(true);
  expect(await response.text()).toContain('zcalc-launcher.desktop');
  expect(await response.text()).toContain('--uninstall');
});

test('importa xls real compartido, no solo texto CSV',async({page})=>{
  await ready(page);
  const book=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet([['Dato',7],['Prueba',21]]),'Datos');
  const bytes=Array.from(new Uint8Array(XLSX.write(book,{type:'array',bookType:'biff8'})));
  const url=await page.evaluate(async bytes=>{
    const form=new FormData();
    form.append('spreadsheets',new File([new Uint8Array(bytes)],'viejo.xls',{type:'application/vnd.ms-excel'}));
    return (await fetch('/share-target',{method:'POST',body:form})).url;
  },bytes);
  await page.goto(url);
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc?.getValue(1,1))).toBe(21);
});
