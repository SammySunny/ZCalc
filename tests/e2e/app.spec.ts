import { expect, test, type Page } from '@playwright/test';
import { readFileSync } from 'node:fs';

type WB = {
  getValue(r: number, c: number, s?: number): unknown;
  getEditText(r: number, c: number): string;
  getDisplay(r: number, c: number): { text: string };
  styleAt(r: number, c: number): Record<string, unknown>;
  sheets: Array<{ name: string; merges: unknown[] }>;
  selection: { active: { row: number; col: number }; range: { r1: number; c1: number; r2: number; c2: number } };
  edit: unknown;
};

const wbEval = <T,>(page: Page, fn: (wb: WB) => T): Promise<T> =>
  page.evaluate(`window.__zcalc ? (${fn.toString()})(window.__zcalc) : undefined`) as Promise<T>;

/** Coordenadas de pantalla del centro de una celda (con zoom 100% y sin paneles inmovilizados). */
async function cellPoint(page: Page, row: number, col: number) {
  const box = (await page.getByTestId('grid').boundingBox())!;
  return { x: box.x + 48 + col * 90 + 45, y: box.y + 24 + row * 22 + 11 };
}

/** Escribe texto presionando Tab y Enter reales (keyboard.type inserta "\t" como carácter). */
async function typeCells(page: Page, text: string) {
  for (const token of text.split(/([\t\n])/)) {
    if (token === '\t') await page.keyboard.press('Tab');
    else if (token === '\n') await page.keyboard.press('Enter');
    else if (token) await page.keyboard.type(token);
  }
}

async function start(page: Page) {
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(e.message));
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  return errors;
}

test.beforeEach(async ({ context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
});

test('escribir datos, fórmulas y navegar', async ({ page }) => {
  const errors = await start(page);
  await page.keyboard.type('Producto');
  await page.keyboard.press('Tab');
  await page.keyboard.type('Precio');
  await page.keyboard.press('Enter');
  expect(await wbEval(page, (wb) => wb.selection.active)).toEqual({ row: 1, col: 0 });
  await typeCells(page, 'Café\t1500.5\n');
  await typeCells(page, 'Té\t800\n');
  await page.keyboard.press('ArrowRight');
  await page.keyboard.type('=SU');
  await expect(page.locator('.fn-list')).toBeVisible();
  await page.keyboard.press('Tab');
  await page.keyboard.type('B2:B3)');
  await page.keyboard.press('Enter');
  expect(await wbEval(page, (wb) => wb.getEditText(3, 1))).toBe('=SUM(B2:B3)');
  expect(await wbEval(page, (wb) => wb.getValue(3, 1))).toBe(2300.5);
  await page.keyboard.press('ArrowUp');
  await expect(page.getByTestId('formula-input')).toHaveValue('=SUM(B2:B3)');
  await expect(page.getByTestId('name-box')).toHaveValue('B4');
  expect(errors).toEqual([]);
});

test('señalar referencias con el mouse y con flechas', async ({ page }) => {
  await start(page);
  await typeCells(page, '5\n7\n');
  await page.keyboard.type('=');
  const a1 = await cellPoint(page, 0, 0);
  await page.mouse.click(a1.x, a1.y);
  await page.keyboard.type('*');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('Enter');
  expect(await wbEval(page, (wb) => wb.getEditText(2, 0))).toBe('=A1*A2');
  expect(await wbEval(page, (wb) => wb.getValue(2, 0))).toBe(35);
});

test('clic en el encabezado selecciona solo esa columna aunque haya celdas combinadas', async ({ page }) => {
  await start(page);
  await typeCells(page, 'Título\n');
  await page.keyboard.press('ArrowUp');
  for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowRight');
  await page.getByTestId('merge').click();
  const box = (await page.getByTestId('grid').boundingBox())!;
  await page.mouse.click(box.x + 48 + 2 * 90 + 45, box.y + 12);
  expect(await wbEval(page, (wb) => wb.selection.range)).toEqual({ r1: 0, c1: 2, r2: 1048575, c2: 2 });
  await page.mouse.click(box.x + 20, box.y + 24 + 22 + 11);
  expect(await wbEval(page, (wb) => wb.selection.range)).toEqual({ r1: 1, c1: 0, r2: 1, c2: 16383 });
});

test('formato, deshacer y rehacer', async ({ page }) => {
  await start(page);
  await typeCells(page, 'Total\n');
  await page.keyboard.press('ArrowUp');
  await page.getByTestId('bold').click();
  await page.keyboard.press('Control+i');
  expect(await wbEval(page, (wb) => wb.styleAt(0, 0))).toMatchObject({ bold: true, italic: true });
  await page.getByTestId('fill-color').click();
  await page.locator('.swatch[title="#ffff00"]').click();
  expect(await wbEval(page, (wb) => wb.styleAt(0, 0).fill)).toBe('#ffff00');
  await page.keyboard.press('Control+z');
  await page.keyboard.press('Control+z');
  expect(await wbEval(page, (wb) => wb.styleAt(0, 0))).toMatchObject({ bold: true });
  expect(await wbEval(page, (wb) => wb.styleAt(0, 0).italic)).toBeFalsy();
  await page.keyboard.press('Control+y');
  expect(await wbEval(page, (wb) => wb.styleAt(0, 0).italic)).toBe(true);
  await page.getByTestId('numfmt').selectOption('0.00%');
  expect(await wbEval(page, (wb) => wb.styleAt(0, 0).numFmt)).toBe('0.00%');
});

test('copiar y pegar ajusta referencias', async ({ page }) => {
  await start(page);
  await typeCells(page, '1\n2\n3\n');
  await page.keyboard.press('Control+Home');
  await page.keyboard.press('ArrowRight');
  await typeCells(page, '=A1*10\n');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('Control+c');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Shift+ArrowDown');
  await page.keyboard.press('Control+v');
  expect(await wbEval(page, (wb) => [wb.getEditText(1, 1), wb.getEditText(2, 1), wb.getValue(2, 1)])).toEqual(['=A2*10', '=A3*10', 30]);
});

test('controlador de relleno crea una serie', async ({ page }) => {
  await start(page);
  await typeCells(page, '1\n2\n');
  await page.keyboard.press('Control+Home');
  await page.keyboard.press('Shift+ArrowDown');
  const box = (await page.getByTestId('grid').boundingBox())!;
  const hx = box.x + 48 + 90 - 1;
  const hy = box.y + 24 + 2 * 22 - 1;
  await page.mouse.move(hx, hy);
  await page.mouse.down();
  const target = await cellPoint(page, 5, 0);
  await page.mouse.move(target.x, target.y, { steps: 5 });
  await page.mouse.up();
  expect(await wbEval(page, (wb) => [2, 3, 4, 5].map((r) => wb.getValue(r, 0)))).toEqual([3, 4, 5, 6]);
});

test('insertar filas desde el menú contextual y gestionar hojas', async ({ page }) => {
  await start(page);
  await typeCells(page, 'a\nb\n');
  await page.keyboard.press('ArrowUp');
  const p = await cellPoint(page, 1, 0);
  await page.mouse.click(p.x, p.y, { button: 'right' });
  await page.getByRole('menuitem', { name: 'Insertar filas arriba' }).click();
  expect(await wbEval(page, (wb) => [wb.getValue(1, 0), wb.getValue(2, 0)])).toEqual([null, 'b']);
  await page.getByTestId('add-sheet').click();
  await page.getByRole('tab', { name: 'Hoja2' }).dblclick();
  await page.getByLabel('Nuevo nombre de hoja').fill('Resumen');
  await page.keyboard.press('Enter');
  await typeCells(page, '=Hoja1!A3&"!"\n');
  expect(await wbEval(page, (wb) => [wb.sheets.map((s) => s.name), wb.getValue(0, 0, 1)])).toEqual([['Hoja1', 'Resumen'], 'b!']);
});

test('guardar como .xlsx (descarga) y volver a abrir', async ({ page }) => {
  await page.addInitScript(() => {
    delete (window as unknown as Record<string, unknown>).showSaveFilePicker;
    delete (window as unknown as Record<string, unknown>).showOpenFilePicker;
  });
  await start(page);
  await typeCells(page, 'Nombre\tMonto\nAna\t10\nLuis\t=B2*3\n');
  await page.keyboard.press('Control+s');
  await page.getByLabel('Nombre del archivo').fill('prueba');
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Descargar' }).click();
  const file = await download;
  expect(file.suggestedFilename()).toBe('prueba.xlsx');
  const path = test.info().outputPath('prueba.xlsx');
  await file.saveAs(path);
  expect(readFileSync(path).subarray(0, 2).toString()).toBe('PK');
  await expect(page.getByTestId('doc-title')).toHaveText('prueba');

  await page.getByRole('menuitem', { name: 'Archivo' }).click();
  await page.getByRole('menuitem', { name: 'Nuevo' }).click();
  await expect.poll(() => wbEval(page, (wb) => wb.getValue(0, 0))).toBeNull();

  const chooser = page.waitForEvent('filechooser');
  await page.keyboard.press('Control+o');
  await (await chooser).setFiles(path);
  await expect.poll(() => wbEval(page, (wb) => wb.getValue(2, 1))).toBe(30);
  expect(await wbEval(page, (wb) => wb.getEditText(2, 1))).toBe('=B2*3');
});

test('al confirmar salida los cambios sin guardar se descartan y se abre una planilla limpia', async ({ page }) => {
  await start(page);
  await typeCells(page, 'persistente\n');
  await expect(page.locator('.status-save')).toHaveText('Cambios sin guardar');
  page.once('dialog',async d=>{expect(d.type()).toBe('beforeunload');await d.accept();});
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  expect(await wbEval(page, (wb) => wb.getValue(0, 0))).toBeNull();
});

test('PWA: manifiesto y service worker', async ({ page }) => {
  await start(page);
  const manifest = await page.evaluate(async () => {
    const href = document.querySelector('link[rel="manifest"]')?.getAttribute('href');
    return href ? (await fetch(href)).json() : null;
  });
  expect(manifest).toMatchObject({ name: 'ZCalc — Hoja de cálculo', display: 'standalone' });
  expect(manifest.icons.length).toBeGreaterThanOrEqual(3);
  expect(manifest.file_handlers[0].accept).toHaveProperty('text/csv');
  await expect.poll(() => page.evaluate(async () => !!(await navigator.serviceWorker.getRegistration())), { timeout: 10_000 }).toBe(true);
});

test('Acerca de ZCalc se cierra con Escape y devuelve el foco a la grilla', async ({ page }) => {
  await start(page);
  await page.getByRole('menuitem',{name:'Ayuda',exact:true}).click();
  await page.getByRole('menuitem',{name:'Acerca de ZCalc',exact:true}).click();
  await expect(page.getByRole('dialog')).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await expect(page.getByTestId('cell-editor')).toBeFocused();
});

test('funciona sin conexión una vez instalada', async ({ page, context }) => {
  await start(page);
  await page.evaluate(async () => {
    await navigator.serviceWorker.ready;
  });
  await page.reload();
  await expect.poll(() => page.evaluate(() => !!navigator.serviceWorker.controller), { timeout: 10_000 }).toBe(true);
  await context.setOffline(true);
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await typeCells(page, '=SUM(1,2)\n');
  expect(await wbEval(page, (wb) => wb.getValue(0, 0))).toBe(3);
  await context.setOffline(false);
});

test('modo oscuro: fondo negro, acento #00FFBC y se recuerda al recargar', async ({ page }) => {
  await page.addInitScript(() => {
    if (!sessionStorage.getItem('init')) {
      localStorage.setItem('zcalc-theme', 'light');
      sessionStorage.setItem('init', '1');
    }
  });
  await start(page);
  const toggle = page.getByTestId('theme-toggle');
  await expect(toggle).toHaveAttribute('aria-checked', 'false');
  await toggle.click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await expect(toggle).toHaveAttribute('aria-checked', 'true');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  const pixel = (x: number, y: number) =>
    page.evaluate(
      ([px, py]) => {
        const c = document.querySelector('.grid-canvas') as HTMLCanvasElement;
        const d = c.getContext('2d')!.getImageData(px * devicePixelRatio, py * devicePixelRatio, 1, 1).data;
        return [d[0], d[1], d[2]];
      },
      [x, y],
    );
  expect(await pixel(400, 300)).toEqual([0, 0, 0]);
  expect(await pixel(48 + 45, 23)).toEqual([0, 255, 188]);
  const menuBg = await page.locator('.menu-bar').evaluate((el) => getComputedStyle(el).backgroundColor);
  expect(menuBg).toBe('rgb(0, 0, 0)');
  await page.reload();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await page.screenshot({ path: test.info().outputPath('oscuro.png') });
});

test('captura de pantalla con formato, combinación y paneles inmovilizados', async ({ page }) => {
  await start(page);
  await typeCells(page, 'Informe de ventas 2026\n');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('Shift+ArrowRight');
  await page.keyboard.press('Shift+ArrowRight');
  await page.keyboard.press('Shift+ArrowRight');
  await page.getByTestId('merge').click();
  await page.getByTestId('bold').click();
  await page.keyboard.press('ArrowDown');
  await typeCells(page, 'Mes\tVentas\tCosto\tMargen\n');
  const months = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio'];
  for (const [i, m] of months.entries()) {
    await typeCells(page, `${m}\t${1000 + i * 250}\t${700 + i * 90}\t=B${i + 3}-C${i + 3}\n`);
  }
  await typeCells(page, 'Total\t=SUM(B3:B8)\t=SUM(C3:C8)\t=SUM(D3:D8)\n');
  await typeCells(page, 'Muy largo texto que desborda a las celdas vecinas vacías\n');
  await page.keyboard.press('Control+Home');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowDown');
  await page.getByRole('menuitem', { name: 'Ver' }).click();
  await page.getByRole('menuitem', { name: 'Inmovilizar en la celda activa' }).click();
  expect(await wbEval(page, (wb) => [wb.getValue(8, 1), wb.getValue(8, 2), wb.getValue(8, 3)])).toEqual([9750, 5550, 4200]);
  await page.screenshot({ path: test.info().outputPath('informe.png') });
});
