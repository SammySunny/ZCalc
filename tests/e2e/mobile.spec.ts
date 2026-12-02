import {expect,test} from '@playwright/test';

test.use({viewport:{width:390,height:844}});

test.beforeEach(async ({page}) => {
  await page.addInitScript(() => {
    window.addEventListener('beforeinstallprompt',e => { if(e.isTrusted) e.stopImmediatePropagation(); },true);
  });
});

for(const width of [320,360,390,412]) {
  test(`celular ${width}px: cabecera compacta sin desbordar y hoja con espacio útil`,async ({page}) => {
    await page.setViewportSize({width,height:844});
    await page.goto('/');
    const grid=page.getByTestId('grid');
    await expect(grid).toBeVisible();
    await expect(page.getByRole('button',{name:'Abrir menú principal'})).toBeVisible();
    await expect(page.getByRole('menubar')).toBeHidden();
    await expect(page.getByRole('toolbar',{name:'Formato',exact:true})).toBeHidden();
    await expect(page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true})).toBeVisible();
    const bounds=(await grid.boundingBox())!;
    expect(bounds.y).toBeLessThan(215);
    expect(bounds.height).toBeGreaterThan(530);
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(width);
    const install=(await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).boundingBox())!;
    expect(install.x+install.width).toBeLessThanOrEqual(width);
    if(width===390) {
      await page.getByTestId('theme-toggle').click();
      await page.screenshot({path:test.info().outputPath('celular-oscuro.png')});
    }
  });
}

test('hamburguesa permite ejecutar comandos y submenús sin hover',async ({page}) => {
  await page.goto('/');
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  const dialog=page.getByRole('dialog',{name:'Menú de ZCalc'});
  await expect(dialog).toBeVisible();
  await dialog.locator('summary').filter({hasText:/^Insertar$/}).click();
  await dialog.getByRole('button',{name:'Hoja nueva',exact:true}).click();
  await expect(dialog).toHaveCount(0);
  await expect(page.getByRole('tab',{name:'Hoja2',exact:true})).toBeVisible();
  await page.getByTestId('cell-editor').focus();
  await page.keyboard.type('Dato');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ArrowUp');
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  await dialog.locator('summary').filter({hasText:/^Editar$/}).click();
  await dialog.locator('summary').filter({hasText:/^Borrar$/}).click();
  await dialog.getByRole('button',{name:'Contenido',exact:true}).click();
  expect(await page.evaluate(() => (window as any).__zcalc.getValue(0,0))).toBeNull();
});

test('Atrás cierra la hamburguesa con subopciones abiertas sin salir ni perder cambios',async ({page})=>{
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.keyboard.type('Trabajo pendiente');
  await page.keyboard.press('Enter');
  const prompts:string[]=[];
  page.on('dialog',async d=>{prompts.push(d.type());await d.dismiss();});
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  const menu=page.getByRole('dialog',{name:'Menú de ZCalc'});
  await menu.locator('summary').filter({hasText:/^Editar$/}).click();
  await menu.locator('summary').filter({hasText:/^Borrar$/}).click();
  await page.goBack();
  await expect(menu).toHaveCount(0);
  await expect(page.getByRole('button',{name:'Abrir menú principal'})).toHaveAttribute('aria-expanded','false');
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(0,0))).toBe('Trabajo pendiente');
  expect(prompts).toEqual([]);
});

test('cerrar y reabrir hamburguesa no acumula entradas y Atrás conserva la navegación normal',async ({page})=>{
  await page.goto('/?anterior=1');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  const initialLength=await page.evaluate(()=>history.length);
  for(let i=0;i<3;i++) {
    await page.getByRole('button',{name:'Abrir menú principal'}).click();
    await page.getByRole('button',{name:'Cerrar',exact:true}).click();
    await expect.poll(()=>page.evaluate(()=>history.state?.zcalcMobileMenu ?? null)).toBeNull();
  }
  // pushState descarta la entrada adelantada de la apertura anterior.
  expect(await page.evaluate(()=>history.length)).toBe(initialLength+1);
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  await page.goBack();
  await expect(page.getByRole('dialog',{name:'Menú de ZCalc'})).toHaveCount(0);
  await page.goBack();
  await expect(page).toHaveURL(/\?anterior=1$/);
});

test('elegir una acción retira la entrada del menú sin cerrar el diálogo nuevo',async ({page})=>{
  await page.goto('/');
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  await page.getByRole('dialog').locator('summary').filter({hasText:/^Ayuda$/}).click();
  await page.getByRole('dialog').getByRole('button',{name:'Acerca de ZCalc',exact:true}).click();
  await expect.poll(()=>page.evaluate(()=>history.state?.zcalcMobileMenu ?? null)).toBeNull();
  await expect(page.getByRole('dialog',{name:'Acerca de ZCalc'})).toBeVisible();
  await page.getByRole('button',{name:'Cerrar',exact:true}).click();
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  await page.goBack();
  await expect(page.getByRole('dialog')).toHaveCount(0);
});

test('Formato es desplegable, cambia la fuente y se puede volver a ocultar',async ({page}) => {
  await page.goto('/');
  const toggle=page.getByRole('button',{name:'Herramientas de formato',exact:true});
  await toggle.click();
  await expect(toggle).toHaveAttribute('aria-expanded','true');
  await page.getByLabel('Fuente',{exact:true}).selectOption('Comic Neue');
  await page.getByTestId('bold').click();
  expect(await page.evaluate(() => (window as any).__zcalc.styleAt(0,0))).toMatchObject({fontFamily:'Comic Neue',bold:true});
  await toggle.click();
  await expect(page.getByRole('toolbar',{name:'Formato',exact:true})).toBeHidden();
  await expect(toggle).toHaveAttribute('aria-expanded','false');
});

test('aviso de instalación visible y descartable; cabecera conserva Instalar',async ({page}) => {
  await page.goto('/');
  const notice=page.getByRole('complementary',{name:'Instalación de ZCalc'});
  await expect(notice).toBeVisible();
  await notice.getByRole('button',{name:'Instalar app',exact:true}).click();
  await expect(page.getByRole('dialog',{name:'Instalar ZCalc',exact:true})).toBeVisible();
  await page.getByRole('button',{name:'Seguir en el navegador'}).click();
  await page.getByRole('button',{name:'Cerrar aviso de instalación'}).click();
  await expect(notice).toHaveCount(0);
  await page.reload();
  await expect(page.getByRole('button',{name:'Abrir menú principal'})).toBeVisible();
  await expect(notice).toHaveCount(0);
  await page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true}).click();
  await expect(page.getByRole('dialog',{name:'Instalar ZCalc',exact:true})).toBeVisible();
});

test('al instalar no se muestra ni aviso ni botón; al rotar vuelve el menú de escritorio',async ({page}) => {
  await page.goto('/');
  await page.getByRole('button',{name:'Abrir menú principal'}).click();
  await page.setViewportSize({width:1100,height:700});
  await expect(page.getByRole('dialog',{name:'Menú de ZCalc'})).toHaveCount(0);
  await expect(page.getByRole('menubar')).toBeVisible();
  await expect(page.getByRole('toolbar',{name:'Formato',exact:true})).toBeVisible();
  await page.setViewportSize({width:390,height:844});
  await page.evaluate(() => window.dispatchEvent(new Event('appinstalled')));
  await expect(page.getByRole('complementary',{name:'Instalación de ZCalc'})).toHaveCount(0);
  await expect(page.getByRole('button',{name:'Instalar ZCalc como aplicación',exact:true})).toHaveCount(0);
});

test('pantalla horizontal pequeña no queda tapada por las herramientas',async ({page}) => {
  await page.setViewportSize({width:740,height:360});
  await page.goto('/');
  const grid=page.getByTestId('grid');
  await expect(grid).toBeVisible();
  expect((await grid.boundingBox())!.height).toBeGreaterThan(130);
  await expect(page.getByRole('complementary',{name:'Instalación de ZCalc'})).toBeHidden();
});

test('toques táctiles reales: abrir y cerrar menú y herramientas',async ({browser,browserName}) => {
  test.skip(browserName==='firefox','Playwright Firefox no emula hasTouch; el diseño sí se prueba en Firefox.');
  const context=await browser.newContext({viewport:{width:390,height:844},hasTouch:true,isMobile:true});
  try {
    const page=await context.newPage();
    await page.goto('http://localhost:4173/');
    await page.getByRole('button',{name:'Abrir menú principal'}).tap();
    await page.getByRole('dialog').locator('summary').filter({hasText:/^Archivo$/}).tap();
    await expect(page.getByRole('dialog').getByRole('button',{name:'Guardar',exact:true})).toBeVisible();
    await page.getByRole('button',{name:'Cerrar',exact:true}).tap();
    await page.getByRole('button',{name:'Abrir menú principal'}).tap();
    await page.getByRole('dialog').locator('summary').filter({hasText:/^Insertar$/}).tap();
    await page.getByRole('dialog').getByRole('button',{name:'Hoja nueva',exact:true}).tap();
    await expect(page.getByRole('tab',{name:'Hoja2',exact:true})).toBeVisible();
    await page.getByRole('button',{name:'Herramientas de formato',exact:true}).tap();
    await expect(page.getByRole('toolbar',{name:'Formato',exact:true})).toBeVisible();
    await page.getByRole('button',{name:'Herramientas de formato',exact:true}).tap();
    await expect(page.getByRole('toolbar',{name:'Formato',exact:true})).toBeHidden();
  } finally { await context.close(); }
});
