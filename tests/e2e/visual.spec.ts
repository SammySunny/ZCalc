import { expect, test } from '@playwright/test';

test.skip(!process.env.VISUAL, 'Solo para revisión visual manual (VISUAL=1)');

test('revisión visual', async ({ page }) => {
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.evaluate(() => {
    const wb = (window as unknown as { __zcalc: any }).__zcalc;
    const rows = [
      ['Región', 'Q1', 'Q2', 'Q3', 'Q4', 'Total', 'Variación'],
      ['Norte', 1200, 1350, 980, 1600, '=SUM(B2:E2)', '=E2/B2-1'],
      ['Sur', 800, 760, 910, 1020, '=SUM(B3:E3)', '=E3/B3-1'],
      ['Centro', 1500, 1620, 1710, 1580, '=SUM(B4:E4)', '=E4/B4-1'],
      ['Cuyo', 430, 520, 610, 390, '=SUM(B5:E5)', '=E5/B5-1'],
      ['Total', '=SUM(B2:B5)', '=SUM(C2:C5)', '=SUM(D2:D5)', '=SUM(E2:E5)', '=SUM(F2:F5)', '=E6/B6-1'],
    ];
    rows.forEach((r, i) => r.forEach((v, j) => wb.setCellInput(i, j, String(v))));
    wb.selectRange({ r1: 0, c1: 0, r2: 0, c2: 6 });
    wb.toggleStyle('bold');
    wb.setStyleProp('fill', '#1e6b45');
    wb.setStyleProp('color', '#ffffff');
    wb.setStyleProp('hAlign', 'center');
    wb.selectRange({ r1: 0, c1: 0, r2: 5, c2: 6 });
    wb.applyBorders('all', '#9aa0a6');
    wb.applyBorders('thickOutline');
    wb.selectRange({ r1: 1, c1: 1, r2: 5, c2: 5 });
    wb.setNumFmt('#,##0.00');
    wb.selectRange({ r1: 1, c1: 6, r2: 5, c2: 6 });
    wb.setNumFmt('0.0%');
    wb.setCondFormats([
      { id: 'a', range: { r1: 1, c1: 6, r2: 5, c2: 6 }, type: 'cellIs', operator: 'lessThan', value1: '0', style: { fill: '#FFC7CE', color: '#9C0006' } },
      { id: 'b', range: { r1: 1, c1: 5, r2: 4, c2: 5 }, type: 'colorScale', minColor: '#F8696B', maxColor: '#63BE7B' },
    ]);
    wb.selectRange({ r1: 5, c1: 0, r2: 5, c2: 6 });
    wb.toggleStyle('bold');
    wb.setCellInput(8, 0, 'Este texto está ajustado dentro de la celda y ocupa varias líneas');
    wb.selectCell(8, 0);
    wb.toggleStyle('wrap');
    wb.setSizes('row', [8], 64);
    wb.setSizes('col', [0], 130);
    wb.setCellInput(8, 2, '31/12/2026');
    wb.selectCell(8, 2);
    wb.setNumFmt('dddd, d "de" mmmm "de" yyyy');
    wb.setCellInput(9, 2, '=1/0');
    wb.setCellInput(10, 2, 'Tachado');
    wb.selectCell(10, 2);
    wb.toggleStyle('strike');
    wb.toggleStyle('underline');
    wb.setCellInput(11, 1, '123456789012');
    wb.selectRange({ r1: 1, c1: 1, r2: 4, c2: 4 });
  });
  await page.screenshot({ path: test.info().outputPath('1-formato.png') });
  await page.getByTestId('theme-toggle').click();
  await page.screenshot({ path: test.info().outputPath('1b-formato-oscuro.png') });
  await page.getByTestId('fill-color').click();
  await page.screenshot({ path: test.info().outputPath('1c-paleta-oscuro.png') });
  await page.keyboard.press('Escape');

  await page.keyboard.press('Control+End');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('=VL');
  await page.screenshot({ path: test.info().outputPath('2-autocompletar.png') });
  await page.keyboard.press('Tab');
  await page.keyboard.type('A3,');
  await page.screenshot({ path: test.info().outputPath('3-ayuda-funcion.png') });
  await page.keyboard.press('Escape');

  const box = (await page.getByTestId('grid').boundingBox())!;
  await page.mouse.click(box.x + 300, box.y + 100, { button: 'right' });
  await page.screenshot({ path: test.info().outputPath('4-menu-contextual.png') });
  await page.keyboard.press('Escape');
  await page.mouse.click(box.x + 600, box.y + 400);
  await page.getByRole('menuitem', { name: 'Formato', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Formato condicional…' }).click();
  await page.screenshot({ path: test.info().outputPath('5-dialogo.png') });
  await page.keyboard.press('Escape');
  await page.getByTestId('theme-toggle').click();
});

test('rendimiento con 100.000 filas', async ({ page }) => {
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  const loadMs = await page.evaluate(() => {
    const W = (window as unknown as { __zcalc: any }).__zcalc;
    const t0 = performance.now();
    const cells: unknown[][] = [];
    for (let r = 0; r < 100_000; r++) cells.push([r, `Fila ${r}`, r * 1.5, `=A${r + 1}*C${r + 1}`]);
    W.hf.setCellContents({ sheet: W.meta.hfId, row: 0, col: 0 }, cells);
    return performance.now() - t0;
  });
  const frames = await page.evaluate(async () => {
    const el = document.querySelector('[data-testid=grid]') as HTMLElement;
    const times: number[] = [];
    for (let i = 0; i < 60; i++) {
      const t0 = performance.now();
      el.scrollTop += 900;
      await new Promise((r) => requestAnimationFrame(() => r(null)));
      times.push(performance.now() - t0);
    }
    times.sort((a, b) => a - b);
    return { median: times[30], p95: times[57], max: times[59] };
  });
  console.log(`carga 100k filas x 4 col: ${loadMs.toFixed(0)} ms; frames de scroll: ${JSON.stringify(frames)}`);
  await page.keyboard.press('Control+End');
  await page.screenshot({ path: test.info().outputPath('6-final.png') });
});
