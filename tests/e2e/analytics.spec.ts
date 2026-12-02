import {test,expect,type Page} from '@playwright/test';
import JSZip from 'jszip';
import {readFile} from 'node:fs/promises';

async function enter(page:Page,text:string) {
  for(const t of text.split(/([\t\n])/)) {
    if(t==='\t') await page.keyboard.press('Tab');else if(t==='\n') await page.keyboard.press('Enter');else if(t) await page.keyboard.type(t);
  }
}
async function menu(page:Page,top:string,item:string) {
  if(await page.getByRole('button',{name:'Abrir menú principal'}).isVisible()) {
    await page.getByRole('button',{name:'Abrir menú principal'}).click();
    await page.getByRole('dialog').locator('summary').filter({hasText:new RegExp(`^${top}$`)}).click();
    await page.getByRole('dialog').getByRole('button',{name:item,exact:true}).click();
  } else {
    await page.getByRole('menuitem',{name:top,exact:true}).click();
    await page.getByRole('menuitem',{name:new RegExp(`^${item.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')}(?:$|\\s)`) }).click();
  }
}
async function seed(page:Page) {
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await enter(page,'Zona\tMes\tVenta\nNorte\tEnero\t10\nSur\tEnero\t20\nNorte\tFebrero\t30\nSur\tFebrero\t40\n');
  await page.keyboard.press('Control+Home');
}

test('crear, editar y eliminar gráfico con vista y datos accesibles; deshacer recupera el gráfico',async({page})=>{
  await seed(page);
  await menu(page,'Insertar','Gráfico…');
  await page.getByLabel('Rango del gráfico').fill('B1:C5');
  await page.getByLabel('Título del gráfico').fill('Ventas mensuales');
  await page.getByLabel('Tipo de gráfico').selectOption('line');
  await page.getByRole('button',{name:'Guardar gráfico',exact:true}).click();
  await expect(page.getByRole('img',{name:'Ventas mensuales'})).toBeVisible();
  await page.locator('.chart-data summary').click();
  await expect(page.locator('.chart-data')).toContainText('Venta');
  await page.getByRole('button',{name:'Editar gráfico',exact:true}).click();
  await page.getByLabel('Título del gráfico').fill('Ventas editadas');
  await page.getByRole('button',{name:'Guardar gráfico',exact:true}).click();
  const download=page.waitForEvent('download');
  await page.getByRole('button',{name:'Descargar SVG',exact:true}).click();
  expect((await download).suggestedFilename()).toBe('Ventas editadas.svg');
  await page.getByRole('button',{name:'Eliminar gráfico',exact:true}).click();
  await expect(page.getByRole('img')).toHaveCount(0);
  await page.getByRole('button',{name:'Cerrar',exact:true}).last().click();
  await page.keyboard.press('Control+z');
  expect(await page.evaluate(()=>(window as any).__zcalc.meta.charts[0].title)).toBe('Ventas editadas');
});

test('tabla dinámica con totales: creación, actualización desde origen y deshacer',async({page})=>{
  await seed(page);
  await menu(page,'Datos','Crear tabla dinámica…');
  await page.getByLabel('Campo de columnas',{exact:true}).selectOption('1');
  await page.getByLabel('Campo de valores',{exact:true}).selectOption('2');
  await page.getByRole('button',{name:'Vista previa',exact:true}).click();
  await expect(page.locator('.analysis-table')).toContainText('Total general');
  await page.getByRole('button',{name:'Crear resumen',exact:true}).click();
  await expect(page.getByRole('tab',{name:'Resumen',exact:true})).toHaveAttribute('aria-selected','true');
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(3,3))).toBe(100);
  await page.getByRole('tab',{name:'Hoja1',exact:true}).click();
  await page.getByTestId('name-box').fill('C2');await page.keyboard.press('Enter');
  await enter(page,'50\n');
  await page.getByRole('tab',{name:'Resumen',exact:true}).click();
  await menu(page,'Datos','Actualizar tabla dinámica');
  await page.getByRole('button',{name:'Actualizar resumen',exact:true}).click();
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(3,3))).toBe(140);
  await page.keyboard.press('Control+z');
  expect(await page.evaluate(()=>(window as any).__zcalc.getValue(3,3))).toBe(100);
});

test('xlsx guarda gráficos nativos y recupera configuración de resumen y gráficos',async({page,browserName})=>{
  await page.addInitScript(()=>{
    Object.defineProperty(window,'showSaveFilePicker',{value:undefined,configurable:true});
    Object.defineProperty(window,'showOpenFilePicker',{value:undefined,configurable:true});
  });
  await seed(page);
  await menu(page,'Insertar','Gráfico…');
  await page.getByLabel('Rango del gráfico').fill('B1:C5');
  await page.getByRole('button',{name:'Guardar gráfico',exact:true}).click();
  await page.getByRole('button',{name:'Cerrar',exact:true}).last().click();
  await menu(page,'Datos','Crear tabla dinámica…');
  await page.getByLabel('Campo de valores',{exact:true}).selectOption('2');
  await page.getByRole('button',{name:'Crear resumen',exact:true}).click();
  await page.keyboard.press('Control+s');
  const download=page.waitForEvent('download');
  await page.getByRole('button',{name:'Descargar',exact:true}).click();
  const d=await download,path=test.info().outputPath('analisis.xlsx');
  await d.saveAs(path);
  const zip=await JSZip.loadAsync(await readFile(path));
  expect(await zip.file('xl/charts/zcalcChart1.xml')!.async('string')).toContain('<c:barChart>');
  await expect(page.getByTestId('doc-title')).not.toContainText('•');
  await menu(page,'Archivo','Nuevo');
  if(browserName==='firefox') {
    // Regresión del automatizador Playwright 1.65 (#43994), no del selector real de Firefox.
    await page.evaluate(()=>{const click=HTMLInputElement.prototype.click;
      HTMLInputElement.prototype.click=function(){if(this.type!=='file') click.call(this);};});
    await page.keyboard.press('Control+o');
    await page.locator('input[type=file]').setInputFiles(path);
  } else {
    const chooser=page.waitForEvent('filechooser');
    await page.keyboard.press('Control+o');await (await chooser).setFiles(path);
  }
  await expect.poll(()=>page.evaluate(()=>(window as any).__zcalc.sheets.length)).toBe(2);
  expect(await page.evaluate(()=>(window as any).__zcalc.sheets[0].charts.length)).toBe(1);
  expect(await page.evaluate(()=>(window as any).__zcalc.sheets[1].pivot.valueField)).toBe(2);
});

test('impresión: área, papel, orientación, encabezados y vista previa',async({page})=>{
  await seed(page);
  await page.keyboard.press('Control+p');
  const dialog=page.getByRole('dialog',{name:'Imprimir / Exportar PDF',exact:true});
  await expect(dialog).toBeVisible();
  await page.getByLabel('Orientación',{exact:true}).selectOption('landscape');
  await page.getByLabel('Área (vacía = datos usados)',{exact:true}).fill('B1:C5');
  await page.getByLabel('Repetir primera fila del área como encabezado').check();
  await page.getByRole('button',{name:'Vista previa de impresión',exact:true}).click();
  const preview=page.frameLocator('iframe[title="Vista previa de impresión"]');
  await expect(preview.locator('thead')).toContainText('Venta');
  await expect(preview.locator('body')).not.toContainText('Zona');
  await expect(dialog).toBeVisible();
});

test('celular: gráficos y resumen disponibles desde hamburguesa sin desbordar',async({page})=>{
  await page.setViewportSize({width:390,height:844});
  await seed(page);
  await menu(page,'Insertar','Gráfico…');
  await page.getByLabel('Rango del gráfico').fill('B1:C5');
  await page.getByRole('button',{name:'Guardar gráfico',exact:true}).click();
  await expect(page.locator('.chart-preview')).toBeVisible();
  expect(await page.evaluate(()=>document.documentElement.scrollWidth)).toBeLessThanOrEqual(390);
  await page.screenshot({path:test.info().outputPath('graficos-celular.png')});
  await page.getByRole('button',{name:'Cerrar',exact:true}).last().click();
  await menu(page,'Datos','Crear tabla dinámica…');
  await page.getByLabel('Campo de valores',{exact:true}).selectOption('2');
  await page.getByRole('button',{name:'Crear resumen',exact:true}).click();
  await expect(page.getByRole('tab',{name:'Resumen',exact:true})).toBeVisible();
});

test('atajos de la fase 6: F11 gráficos, Mayús+F11 nueva hoja y Ctrl+1 formato',async({page})=>{
  await seed(page);
  await page.keyboard.press('F11');
  await expect(page.getByRole('dialog',{name:'Gráficos de la hoja'})).toBeVisible();
  await page.getByRole('button',{name:'Cerrar',exact:true}).last().click();
  await page.keyboard.press('Shift+F11');
  await expect(page.getByRole('tab',{name:'Hoja2',exact:true})).toBeVisible();
  await page.keyboard.press('Control+1');
  await expect(page.getByRole('dialog',{name:'Formato de número personalizado'})).toBeVisible();
});
