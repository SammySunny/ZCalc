import {expect,test} from '@playwright/test';

test.beforeEach(async ({page})=>{
  await page.addInitScript(()=>{
    // Evitar el aviso nativo real: cada prueba controla cuándo hay un evento disponible.
    window.addEventListener('beforeinstallprompt',e=>{if(e.isTrusted) e.stopImmediatePropagation();},true);
  });
});

test('Instalar siempre está disponible y muestra una guía cuando no hay API nativa',async ({page,browserName})=>{
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  const dialog=page.getByRole('dialog',{name:'Instalar ZCalc',exact:true});
  await expect(dialog).toBeVisible();
  await expect(dialog.getByLabel('Enlace de ZCalc')).toHaveValue('http://localhost:4173/');
  await expect(dialog.getByRole('button',{name:'Instalar ahora'})).toHaveCount(0);
  if(browserName==='firefox') {
    await expect(dialog).toContainText('PWAsForFirefox');
    await expect(dialog).toContainText('programa complementario');
    await page.screenshot({path:test.info().outputPath('instalar-firefox-linux.png')});
  }
  await page.getByRole('button',{name:'Seguir en el navegador'}).click();
  await expect(dialog).toHaveCount(0);
  await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await page.getByRole('menuitem',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  await expect(dialog).toBeVisible();
});

test('usa el evento nativo si está disponible y oculta Instalar al confirmar la instalación',async ({page})=>{
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.evaluate(()=>{
    const event=new Event('beforeinstallprompt',{cancelable:true});
    Object.assign(event,{prompt:async()=>{(window as any).__promptInvoked=true;},userChoice:Promise.resolve({outcome:'accepted'})});
    window.dispatchEvent(event);
  });
  await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  expect(await page.evaluate(()=>(window as any).__promptInvoked)).toBe(true);
  await page.evaluate(()=>window.dispatchEvent(new Event('appinstalled')));
  await expect(page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true})).toHaveCount(0);
});

test('conserva el instalador recibido antes de cargar React y las fuentes',async ({page})=>{
  let release!:()=>void;
  const gate=new Promise<void>(resolve=>{release=resolve;});
  await page.route('**/*.woff2',async route=>{await gate;await route.continue();});
  try {
    await page.goto('/',{waitUntil:'domcontentloaded'});
    await page.evaluate(()=>{
      const event=new Event('beforeinstallprompt',{cancelable:true});
      Object.assign(event,{prompt:async()=>{(window as any).__earlyPromptCalls=((window as any).__earlyPromptCalls ?? 0)+1;},userChoice:Promise.resolve({outcome:'dismissed'})});
      window.dispatchEvent(event);
    });
    expect(await page.evaluate(()=>!!(window as any).__zcalc)).toBe(false);
    release();
    await expect(page.getByTestId('cell-editor')).toBeFocused();
    await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
    expect(await page.evaluate(()=>(window as any).__earlyPromptCalls)).toBe(1);
    await expect(page.getByRole('dialog',{name:'Instalar ZCalc',exact:true})).toHaveCount(0);
    await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
    await expect(page.getByRole('dialog',{name:'Instalar ZCalc',exact:true})).toBeVisible();
    expect(await page.evaluate(()=>(window as any).__earlyPromptCalls)).toBe(1);
  } finally {release();}
});

test('si Chrome ofrece la instalación con la guía abierta, permite instalar sin buscar en el menú',async ({page})=>{
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  await page.evaluate(()=>{
    const event=new Event('beforeinstallprompt',{cancelable:true});
    Object.assign(event,{prompt:async()=>{(window as any).__latePrompt=true;},userChoice:Promise.resolve({outcome:'dismissed'})});
    window.dispatchEvent(event);
  });
  const dialog=page.getByRole('dialog',{name:'Instalar ZCalc',exact:true});
  await expect(dialog).toContainText('lista para instalar');
  await dialog.getByRole('button',{name:'Instalar ahora',exact:true}).click();
  expect(await page.evaluate(()=>(window as any).__latePrompt)).toBe(true);
});

test('guía de instalación adaptada a Firefox Android',async ({page})=>{
  await page.setViewportSize({width:390,height:844});
  await page.addInitScript(()=>{
    Object.defineProperty(navigator,'userAgent',{value:'Mozilla/5.0 (Android 16; Mobile; rv:158.0) Gecko/158.0 Firefox/158.0'});
  });
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  await expect(page.getByRole('dialog')).toContainText('Instalar desde Firefox en Android');
  await expect(page.getByRole('dialog')).toContainText('Añadir a pantalla de inicio');
});

test('guía de Firefox Windows usa la instalación de la barra del navegador',async ({page})=>{
  await page.addInitScript(()=>{
    Object.defineProperty(navigator,'userAgent',{value:'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:158.0) Gecko/20100101 Firefox/158.0'});
  });
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  await expect(page.getByRole('dialog')).toContainText('Instalar desde Firefox en Windows');
  await expect(page.getByRole('dialog')).toContainText('barra de direcciones');
});

test('edición, archivo descargable y apertura limpia sin conexión funcionan sin File System Access',async ({page,context,browserName})=>{
  await page.addInitScript(()=>{
    Object.defineProperty(window,'showSaveFilePicker',{value:undefined,configurable:true});
    Object.defineProperty(window,'showOpenFilePicker',{value:undefined,configurable:true});
  });
  const errors:string[]=[];
  page.on('pageerror',e=>errors.push(e.message));
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.keyboard.type('=SUM(2,3)');
  await page.keyboard.press('Enter');
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe(5);
  await expect(page.locator('.status-save')).toHaveText('Cambios sin guardar');
  await page.keyboard.press('Control+s');
  await expect(page.getByRole('dialog',{name:'Guardar como'})).toBeVisible();
  const download=page.waitForEvent('download');
  await page.getByRole('button',{name:'Descargar',exact:true}).click();
  const downloaded=await download;
  expect(downloaded.suggestedFilename()).toMatch(/\.xlsx$/);
  const file=test.info().outputPath('firefox-compatible.xlsx');
  await downloaded.saveAs(file);
  await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await page.getByRole('menuitem',{name:'Nuevo',exact:true}).click();
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc?.getValue(0,0))).toBeNull();
  if(browserName==='firefox') {
    // Playwright 1.65/Firefox emite cancel antes de change al interceptar el selector nativo:
    // https://github.com/microsoft/playwright/issues/43994 . Usar FileList directamente;
    // no modificar el manejo de cancel en la app para compensar un error del automatizador.
    await page.evaluate(()=>{
      const click=HTMLInputElement.prototype.click;
      HTMLInputElement.prototype.click=function() { if(this.type!=='file') click.call(this); };
    });
  }
  const chooser=browserName==='firefox'?null:page.waitForEvent('filechooser');
  await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await page.getByRole('menuitem',{name:/^Abrir…/}).click();
  if(chooser) await (await chooser).setFiles(file);
  else await page.locator('input[type=file]').setInputFiles(file);
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc?.getValue(0,0))).toBe(5);
  await page.evaluate(async()=>navigator.serviceWorker.ready);
  await page.reload();
  await expect.poll(()=>page.evaluate(()=>!!navigator.serviceWorker.controller)).toBe(true);
  await context.setOffline(true);
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBeNull();
  expect(errors).toEqual([]);
});

test('no ofrece volver a instalar cuando ya se ejecuta en ventana independiente',async ({page})=>{
  await page.addInitScript(()=>{
    const original=window.matchMedia.bind(window);
    window.matchMedia=(query:string)=>{
      const media=original(query);
      if(query==='(display-mode: standalone)') Object.defineProperty(media,'matches',{value:true});
      return media;
    };
  });
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await expect(page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true})).toHaveCount(0);
});
