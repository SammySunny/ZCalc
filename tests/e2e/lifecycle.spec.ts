import {expect,test} from '@playwright/test';

test.beforeEach(async({page})=>{
  await page.addInitScript(()=>{
    Object.defineProperty(window,'showSaveFilePicker',{value:undefined,configurable:true});
  });
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
});

test('cerrar avisa aunque el cambio siga en edición; cancelar conserva la aplicación',async({page})=>{
  await page.keyboard.type('Pendiente sin Enter');
  const prompt=page.waitForEvent('dialog');
  await page.close({runBeforeUnload:true});
  const dialog=await prompt;
  expect(dialog.type()).toBe('beforeunload');
  await dialog.dismiss();
  expect(page.isClosed()).toBe(false);
  await expect(page.getByTestId('cell-editor')).toHaveValue('Pendiente sin Enter');
});

test('confirmar cierre descarta los cambios y la siguiente apertura queda limpia',async({page,context})=>{
  await page.keyboard.type('No debe restaurarse');
  await page.keyboard.press('Enter');
  await expect(page.locator('.status-save')).toHaveText('Cambios sin guardar');
  const prompt=page.waitForEvent('dialog');
  await page.close({runBeforeUnload:true});
  const dialog=await prompt;
  expect(dialog.type()).toBe('beforeunload');
  const closed=page.waitForEvent('close');
  await dialog.accept();
  await closed;
  const next=await context.newPage();
  await next.goto('/');
  await expect(next.getByTestId('cell-editor')).toBeFocused();
  expect(await next.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
  await next.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await next.getByRole('menuitem',{name:'Recientes…',exact:true}).click();
  await expect(next.locator('.recent-open')).toHaveCount(0);
});

test('una planilla guardada cierra sin aviso y se abre vacía; Recientes solo conserva la copia guardada',async({page,context})=>{
  await page.keyboard.type('Versión guardada');
  await page.keyboard.press('Enter');
  await page.keyboard.press('Control+s');
  const download=page.waitForEvent('download');
  await page.getByRole('button',{name:'Descargar',exact:true}).click();
  await download;
  await expect(page.getByTestId('doc-title')).not.toContainText('•');
  const prompts:string[]=[];
  page.on('dialog',async d=>{prompts.push(d.type());await d.dismiss();});
  const closed=page.waitForEvent('close');
  await page.close({runBeforeUnload:true});
  await closed;
  expect(prompts).toEqual([]);
  const next=await context.newPage();
  await next.goto('/');
  await expect(next.getByTestId('cell-editor')).toBeFocused();
  expect(await next.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
  await next.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await next.getByRole('menuitem',{name:'Recientes…',exact:true}).click();
  await next.locator('.recent-open').first().click();
  await expect.poll(()=>next.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('Versión guardada');
  await next.keyboard.type('Cambio descartado');
  await next.keyboard.press('Enter');
  next.once('dialog',d=>d.accept());
  await next.reload();
  await expect(next.getByTestId('cell-editor')).toBeFocused();
  await next.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await next.getByRole('menuitem',{name:'Recientes…',exact:true}).click();
  await next.locator('.recent-open').first().click();
  await expect.poll(()=>next.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('Versión guardada');
});

test('Nuevo ofrece confirmar/cancelar antes de descartar y no guarda un borrador',async({page})=>{
  await page.keyboard.type('Trabajo');
  await page.keyboard.press('Enter');
  const create=async()=>{
    await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
    await page.getByRole('menuitem',{name:'Nuevo',exact:true}).click();
  };
  await create();
  await expect(page.getByRole('dialog',{name:'Cambios sin guardar'})).toContainText('se perderán');
  await page.getByRole('button',{name:'Cancelar',exact:true}).click();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('Trabajo');
  await create();
  await page.getByRole('button',{name:'Descartar y continuar'}).click();
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
});

test('cancelar Guardar como no marca el documento como guardado',async({page})=>{
  await page.keyboard.type('Todavía pendiente');
  await page.keyboard.press('Enter');
  await page.keyboard.press('Control+s');
  await page.getByRole('dialog',{name:'Guardar como'}).getByRole('button',{name:'Cancelar',exact:true}).click();
  await expect(page.locator('.status-save')).toHaveText('Cambios sin guardar');
  const prompt=page.waitForEvent('dialog');
  await page.close({runBeforeUnload:true});
  const dialog=await prompt;
  expect(dialog.type()).toBe('beforeunload');
  await dialog.dismiss();
  expect(page.isClosed()).toBe(false);
});

test('no restaura ni borra los borradores antiguos de versiones anteriores',async({page})=>{
  await page.evaluate(async()=>{
    const wb=(window as any).__zcalc;
    const data=wb.toData();
    data.sheets[0].cells=[['Borrador antiguo']];
    const db=await new Promise<IDBDatabase>((resolve,reject)=>{
      const r=indexedDB.open('zcalc',1);
      r.onupgradeneeded=()=>{
        r.result.createObjectStore('docs',{keyPath:'id'}).createIndex('updatedAt','updatedAt');
        r.result.createObjectStore('docData',{keyPath:'id'});
        r.result.createObjectStore('kv');
      };
      r.onsuccess=()=>resolve(r.result);r.onerror=()=>reject(r.error);
    });
    await new Promise<void>((resolve,reject)=>{
      const tx=db.transaction(['docs','docData','kv'],'readwrite');
      tx.objectStore('docs').put({id:'legacy',title:'Borrador anterior',updatedAt:Date.now(),unsaved:true});
      tx.objectStore('docData').put({id:'legacy',data});
      tx.objectStore('kv').put('legacy','lastDoc');
      tx.oncomplete=()=>resolve();tx.onerror=()=>reject(tx.error);
    });
    db.close();
  });
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
  await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await page.getByRole('menuitem',{name:'Recientes…',exact:true}).click();
  await expect(page.locator('.recent-open')).toContainText('Borrador anterior');
});
