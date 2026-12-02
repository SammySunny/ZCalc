import { expect, test, type Page } from '@playwright/test';

async function enter(page: Page, text: string) {
  for (const t of text.split(/([\t\n])/)) {
    if(t === '\t') await page.keyboard.press('Tab');
    else if(t === '\n') await page.keyboard.press('Enter');
    else if(t) await page.keyboard.type(t);
  }
}
async function menu(page: Page, item: string) {
  await page.getByRole('menuitem',{name:'Datos',exact:true}).click();
  await page.getByRole('menuitem',{name:item,exact:true}).click();
}
async function value(page: Page, r: number, c: number) {
  return page.evaluate(([r,c]) => (window as any).__zcalc.getValue(r,c), [r,c]);
}
test.beforeEach(async ({page}) => {
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
});

test('ordenar desde el diálogo mueve filas, conserva fórmulas y permite deshacer',async ({page}) => {
  await enter(page,'Nombre\tMonto\tDoble\nCarla\t30\t=B2*2\nAna\t10\t=B3*2\nBruno\t20\t=B4*2\n');
  await page.keyboard.press('Control+Home');
  await menu(page,'Ordenar…');
  const dialog=page.getByRole('dialog',{name:'Ordenar datos'});
  await dialog.getByLabel('Los datos tienen encabezados').check();
  await dialog.getByRole('button',{name:'Ordenar',exact:true}).click();
  expect(await value(page,1,0)).toBe('Ana');
  expect(await value(page,1,2)).toBe(20);
  await page.keyboard.press('Control+z');
  expect(await value(page,1,0)).toBe('Carla');
});

test('filtro oculta filas, navegación y copia; se conserva al guardar y abrir Recientes',async ({page,context}) => {
  await context.grantPermissions(['clipboard-read','clipboard-write']);
  await enter(page,'Nombre\tCiudad\nAna\tRosario\nBruno\tCórdoba\nCarla\tRosario\n');
  await page.keyboard.press('Control+Home');
  await menu(page,'Filtro');
  await page.getByRole('button',{name:'Filtrar columna 2',exact:true}).click();
  await page.getByRole('button',{name:'Ninguno',exact:true}).click();
  await page.getByLabel('Rosario',{exact:true}).check();
  await page.getByRole('button',{name:'Aplicar filtro',exact:true}).click();
  await page.screenshot({path:test.info().outputPath('filtro.png')});
  expect(await page.evaluate(() => [...(window as any).__zcalc.meta.filter.hidden])).toEqual([2]);
  const box=(await page.getByTestId('grid').boundingBox())!;
  // La tercera fila visible debe ser Carla (fila 4), no Bruno (fila 3).
  await page.mouse.click(box.x+90,box.y+24+2*22+11);
  await expect(page.getByTestId('name-box')).toHaveValue('A4');
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('name-box')).toHaveValue('A2');
  await page.keyboard.press('Shift+ArrowDown');
  await page.keyboard.press('Control+c');
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('Ana\nCarla');
  await page.evaluate(()=>Object.defineProperty(window,'showSaveFilePicker',{value:undefined,configurable:true}));
  await page.keyboard.press('Control+s');
  const download=page.waitForEvent('download');
  await page.getByRole('button',{name:'Descargar',exact:true}).click();
  await download;
  await expect(page.getByTestId('doc-title')).not.toContainText('•');
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  expect(await value(page,0,0)).toBeNull();
  await page.getByRole('menuitem',{name:'Archivo',exact:true}).click();
  await page.getByRole('menuitem',{name:'Recientes…',exact:true}).click();
  await page.getByRole('dialog').locator('.recent-open').first().click();
  await expect(page.getByRole('button',{name:'Filtrar columna 2',exact:true})).toBeVisible();
  expect(await page.evaluate(() => [...(window as any).__zcalc.meta.filter.hidden])).toEqual([2]);
  await menu(page,'Borrar filtros');
  expect(await page.evaluate(() => (window as any).__zcalc.meta.filter.hidden.size)).toBe(0);
});

test('validación de lista: desplegable, rechazo sin perder edición y advertencia confirmable',async ({page}) => {
  await menu(page,'Validación de datos…');
  const dialog=page.getByRole('dialog',{name:'Validación de datos',exact:true});
  await page.screenshot({path:test.info().outputPath('validacion.png')});
  await dialog.getByLabel('Origen de la lista').fill('Sí,No');
  await dialog.getByRole('button',{name:'Aplicar validación'}).click();
  await page.getByLabel('Elegir valor de la lista').selectOption({label:'Sí'});
  expect(await value(page,0,0)).toBe('Sí');
  await enter(page,'Otro\n');
  await expect(page.getByRole('dialog',{name:'Valor no válido'})).toBeVisible();
  expect(await value(page,0,0)).toBe('Sí');
  await page.getByRole('button',{name:'Volver a editar'}).click();
  await expect(page.getByTestId('cell-editor')).toHaveValue('Otro');
  await page.keyboard.press('Escape');
  await menu(page,'Validación de datos…');
  await page.getByLabel('Ante un valor no válido').selectOption('warning');
  await page.getByRole('button',{name:'Aplicar validación'}).click();
  await enter(page,'Otro\n');
  await page.getByRole('button',{name:'Aceptar de todos modos'}).click();
  expect(await value(page,0,0)).toBe('Otro');
});

test('ocultar y mostrar columnas con selección de encabezado',async ({page}) => {
  await enter(page,'Uno\tDos\tTres\n');
  const box=(await page.getByTestId('grid').boundingBox())!;
  await page.mouse.click(box.x+48+90+45,box.y+12);
  await menu(page,'Ocultar columnas');
  await page.mouse.click(box.x+48+90+45,box.y+24+11);
  await expect(page.getByTestId('name-box')).toHaveValue('C1');
  await page.getByTestId('name-box').fill('A:C');
  await page.keyboard.press('Enter');
  await menu(page,'Mostrar columnas seleccionadas');
  expect(await page.evaluate(() => (window as any).__zcalc.meta.hiddenCols.size)).toBe(0);
});

test('quitar duplicados desde Datos',async ({page}) => {
  await enter(page,'Nombre\tMonto\nAna\t10\nAna\t10\nBruno\t20\n');
  await page.keyboard.press('Control+Home');
  await menu(page,'Quitar duplicados…');
  await page.getByLabel('Los datos tienen encabezados').check();
  await page.getByRole('dialog').getByRole('button',{name:'Quitar duplicados',exact:true}).click();
  expect(await value(page,2,0)).toBe('Bruno');
  expect(await value(page,3,0)).toBeNull();
});
