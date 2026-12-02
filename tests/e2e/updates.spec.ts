import {createServer,type Server} from 'node:http';
import {readFile} from 'node:fs/promises';
import {extname,resolve,sep} from 'node:path';
import {expect,test,type Page} from '@playwright/test';
import {importXlsx} from '../../src/io/xlsx';
import {readFileSync} from 'node:fs';

// Servidor aislado: cambia un SW real para verificar activación/recarga sin publicar builds de prueba.
let server:Server;
let origin:string;
let revision=1;
test.beforeAll(async()=>{
  const root=resolve('dist');
  server=createServer(async(req,res)=>{
    const path=new URL(req.url ?? '/', 'http://localhost').pathname;
    res.setHeader('Cache-Control','no-store');
    if(path==='/sw.js') {
      res.setHeader('Content-Type','application/javascript');
      res.setHeader('Service-Worker-Allowed','/');
      res.end(`const revision=${revision};
        self.addEventListener('install',event=>event.waitUntil(self.skipWaiting()));
        self.addEventListener('activate',event=>event.waitUntil(self.clients.claim()));`);
      return;
    }
    const file=resolve(root,`.${path==='/'?'/index.html':path}`);
    if(!file.startsWith(root+sep)) {res.writeHead(403).end();return;}
    try {
      const content=await readFile(file);
      const mime:Record<string,string>={'.html':'text/html','.js':'application/javascript','.css':'text/css','.json':'application/json','.webmanifest':'application/manifest+json','.svg':'image/svg+xml','.woff2':'font/woff2'};
      res.setHeader('Content-Type',mime[extname(file)] ?? 'application/octet-stream');
      res.end(content);
    } catch {res.writeHead(404).end();}
  });
  await new Promise<void>(done=>server.listen(0,'127.0.0.1',done));
  origin=`http://127.0.0.1:${(server.address() as {port:number}).port}`;
});
test.afterAll(async()=>{await new Promise<void>((done,reject)=>server.close(error=>error?reject(error):done()));});

async function open(page:Page) {
  await page.addInitScript(()=>{
    Object.defineProperty(window,'showSaveFilePicker',{value:undefined,configurable:true});
  });
  await page.goto(origin);
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.evaluate(async()=>navigator.serviceWorker.ready);
  await expect.poll(()=>page.evaluate(()=>!!navigator.serviceWorker.controller)).toBe(true);
}
async function update(page:Page) {
  revision++;
  await page.evaluate(async()=>{await (await navigator.serviceWorker.ready).update();});
}

test('actualiza y reinicia automáticamente una planilla limpia, sin botón ni confirmación',async({page})=>{
  await open(page);
  const prompts:string[]=[];
  page.on('dialog',async d=>{prompts.push(d.type());await d.dismiss();});
  const reloaded=page.waitForEvent('load');
  await update(page);
  await reloaded;
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
  expect(prompts).toEqual([]);
});

test('no interrumpe un diálogo abierto; al cerrarlo termina el reinicio automático',async({page})=>{
  await open(page);
  await page.getByRole('menuitem',{name:'Ayuda',exact:true}).click();
  await page.getByRole('menuitem',{name:'Acerca de ZCalc',exact:true}).click();
  await update(page);
  await expect(page.locator('.update-banner')).toBeVisible();
  await expect(page.getByRole('dialog',{name:'Acerca de ZCalc'})).toBeVisible();
  const reloaded=page.waitForEvent('load');
  await page.getByRole('button',{name:'Cerrar',exact:true}).click();
  await reloaded;
  await expect(page.getByTestId('cell-editor')).toBeFocused();
});

test('una ventana limpia se reinicia pero no arrastra los cambios de otra; al guardar la otra reinicia sola',async({page,context})=>{
  await open(page);
  const dirty=await context.newPage();
  await open(dirty);
  await dirty.keyboard.type('Edición pendiente');
  // Simula que el servidor ya no conserva los chunks antiguos tras publicar.
  await dirty.route('**/assets/xlsx-*.js',route=>route.abort());
  const prompts:string[]=[];
  dirty.on('dialog',async d=>{prompts.push(d.type());await d.dismiss();});
  const cleanReloaded=page.waitForEvent('load');
  await update(page);
  await cleanReloaded;
  await expect(dirty.getByRole('status',{name:'Actualización automática'})).toContainText('al guardar');
  await expect(dirty.getByTestId('cell-editor')).toHaveValue('Edición pendiente');
  expect(prompts).toEqual([]);
  await dirty.keyboard.press('Control+s');
  // El atajo de archivo confirma la edición al guardar el documento.
  const downloaded=dirty.waitForEvent('download');
  const restarted=dirty.waitForEvent('load');
  await dirty.getByRole('button',{name:'Descargar',exact:true}).click();
  const file=await downloaded;
  await dirty.unroute('**/assets/xlsx-*.js');
  const path=test.info().outputPath('antes-del-reinicio.xlsx');
  await file.saveAs(path);
  await restarted;
  await expect(dirty.getByTestId('cell-editor')).toBeFocused();
  expect(await dirty.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
  const data=readFileSync(path);
  const book=await importXlsx(data.buffer.slice(data.byteOffset,data.byteOffset+data.byteLength) as ArrayBuffer);
  expect(book.sheets[0].cells[0][0]).toBe('Edición pendiente');
  expect(prompts).toEqual([]);
});

test('editar durante un guardado lento no se marca como guardado ni permite reinicio',async({page})=>{
  await open(page);
  await page.keyboard.type('Primera versión');
  await page.keyboard.press('Enter');
  await update(page);
  await expect(page.getByRole('status',{name:'Actualización automática'})).toBeVisible();
  await page.evaluate(()=>{
    Object.defineProperty(window,'showOpenFilePicker',{value:async()=>[],configurable:true});
    Object.defineProperty(window,'showSaveFilePicker',{value:async()=>({
      name:'lento.xlsx',
      createWritable:async()=>({
        write:async()=>new Promise<void>(resolve=>{
          (window as any).__writing=true;
          (window as any).__finishWriting=resolve;
        }),
        close:async()=>{},
      }),
    }),configurable:true});
  });
  await page.keyboard.press('Control+s');
  await expect.poll(()=>page.evaluate(()=>(window as any).__writing)).toBe(true);
  await page.evaluate(()=>{
    (window as any).__zcalc.setCellInput(0,0,'Cambio mientras se guarda');
    (window as any).__finishWriting();
  });
  await expect(page.locator('.status-save')).toHaveText('Cambios sin guardar');
  await expect(page.getByRole('status',{name:'Actualización automática'})).toContainText('al guardar');
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('Cambio mientras se guarda');
});
