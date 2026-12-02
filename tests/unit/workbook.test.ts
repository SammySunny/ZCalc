import { describe, expect, it } from 'vitest';
import { Workbook, normalizeSeparators } from '../../src/engine/workbook';
import { cellKey, MAX_ROWS } from '../../src/engine/types';
import { parseRange, rangeName, colToName, nameToCol } from '../../src/engine/address';
import { Axis } from '../../src/engine/axis';
import { findReferences, formulaToXlsx, formulaFromXlsx, functionPrefixAt, canInsertReference } from '../../src/engine/formula';
import { formatNumber, changeDecimals } from '../../src/engine/format';

describe('direcciones', () => {
  it('convierte columnas', () => {
    expect(colToName(0)).toBe('A');
    expect(colToName(25)).toBe('Z');
    expect(colToName(26)).toBe('AA');
    expect(colToName(16383)).toBe('XFD');
    expect(nameToCol('XFD')).toBe(16383);
  });
  it('interpreta rangos', () => {
    expect(parseRange('b3:a1')).toEqual({ r1: 0, c1: 0, r2: 2, c2: 1 });
    expect(rangeName(parseRange('C:D')!)).toBe('C:D');
    expect(rangeName(parseRange('3:7')!)).toBe('3:7');
    expect(parseRange('ZZZZ1')).toBeNull();
  });
});

describe('ejes', () => {
  it('calcula posiciones con tamaños personalizados', () => {
    const a = new Axis(20, new Map([[2, 50], [5, 10]]), 100);
    expect(a.offsetOf(0)).toBe(0);
    expect(a.offsetOf(3)).toBe(20 + 20 + 50);
    expect(a.offsetOf(6)).toBe(20 * 4 + 50 + 10);
    expect(a.indexAt(89)).toBe(2);
    expect(a.indexAt(90)).toBe(3);
    expect(a.indexAt(1e9)).toBe(99);
  });
});

describe('fórmulas', () => {
  it('encuentra referencias fuera de textos', () => {
    const refs = findReferences('=SUM(A1:B2)+Hoja2!C3+"D4"+LOG10(5)');
    expect(refs.map((r) => r.text)).toEqual(['A1:B2', 'Hoja2!C3']);
  });
  it('autocompleta y señala', () => {
    expect(functionPrefixAt('=1+SU', 5)).toEqual({ prefix: 'SU', start: 3 });
    expect(functionPrefixAt('="SU', 4)).toBeNull();
    expect(canInsertReference('=SUM(', 5)).toBe(true);
    expect(canInsertReference('=A1', 3)).toBe(false);
  });
  it('traduce prefijos de Excel', () => {
    expect(formulaFromXlsx('_xlfn.XLOOKUP(A1,B:B,C:C)')).toBe('=XLOOKUP(A1,B:B,C:C)');
    expect(formulaToXlsx('=XLOOKUP(A1,B:B,C:C)+SUM(1)')).toBe('_xlfn.XLOOKUP(A1,B:B,C:C)+SUM(1)');
    expect(formulaToXlsx('="IFS("&IFS(1,2)')).toBe('"IFS("&_xlfn.IFS(1,2)');
  });
  it('acepta ; como separador', () => {
    expect(normalizeSeparators('=SUMA(A1;"a;b";{1;2})')).toBe('=SUMA(A1,"a;b",{1;2})');
  });
});

describe('formato General en columnas angostas', () => {
  const measure = (s: string) => s.length * 7;
  it('reduce decimales y pasa a notación científica como Excel', async () => {
    const { fitGeneral } = await import('../../src/grid/renderer');
    expect(fitGeneral(3.14159265, 45, measure)).toBe('3.1416');
    expect(fitGeneral(123456789012, 63, measure)).toBe('1.235E+11');
    expect(fitGeneral(0.000001234, 56, measure)).toBe('1.23E-06');
    expect(fitGeneral(123456789, 10, measure)).toBeNull();
  });
});

describe('formato', () => {
  it('formatea números y fechas', () => {
    expect(formatNumber(1234.567, '#,##0.00')).toBe('1,234.57');
    expect(formatNumber(45296, 'dd/mm/yyyy')).toBe('05/01/2024');
    expect(formatNumber(0.125, undefined, 'NUMBER_PERCENT')).toBe('12.5%');
    expect(formatNumber(45296, 'dddd, d "de" mmmm "de" yyyy')).toBe('viernes, 5 de enero de 2024');
    expect(changeDecimals('0.00', 1, 0)).toBe('0.000');
    expect(changeDecimals(undefined, -1, 1.25)).toBe('0.0');
  });
});

describe('libro', () => {
  it('calcula fórmulas y deshace', () => {
    const wb = Workbook.empty();
    wb.setCellInput(0, 0, '2');
    wb.setCellInput(0, 1, '3');
    wb.setCellInput(0, 2, '=A1*B1');
    expect(wb.getValue(0, 2)).toBe(6);
    wb.undo();
    expect(wb.getValue(0, 2)).toBeNull();
    wb.redo();
    expect(wb.getValue(0, 2)).toBe(6);
    wb.setCellInput(1, 0, '=SUMA(A1;B1)');
    expect(wb.getDisplay(1, 0).text).toBe('#NAME?');
    wb.setCellInput(1, 0, '=SUM(A1;B1)');
    expect(wb.getValue(1, 0)).toBe(5);
  });

  it('aplica formato automático a fechas y lo deshace junto con el valor', () => {
    const wb = Workbook.empty();
    wb.setCellInput(0, 0, '05/01/2024');
    expect(wb.styleAt(0, 0).numFmt).toBe('dd/mm/yyyy');
    expect(wb.getDisplay(0, 0).text).toBe('05/01/2024');
    expect(wb.getEditText(0, 0)).toBe('05/01/2024');
    wb.undo();
    expect(wb.styleAt(0, 0).numFmt).toBeUndefined();
  });

  it('desplaza estilos y combinaciones al insertar filas, con deshacer', () => {
    const wb = Workbook.empty();
    wb.setCellInput(2, 0, 'x');
    wb.selectCell(2, 0);
    wb.toggleStyle('bold');
    wb.selectRange({ r1: 1, c1: 1, r2: 3, c2: 2 });
    wb.mergeCells();
    wb.insert('row', 0, 2);
    expect(wb.getValue(4, 0)).toBe('x');
    expect(wb.meta.styles.get(cellKey(4, 0))?.bold).toBe(true);
    expect(wb.meta.merges[0]).toEqual({ r1: 3, c1: 1, r2: 5, c2: 2 });
    wb.undo();
    expect(wb.getValue(2, 0)).toBe('x');
    expect(wb.meta.styles.get(cellKey(2, 0))?.bold).toBe(true);
    expect(wb.meta.merges[0]).toEqual({ r1: 1, c1: 1, r2: 3, c2: 2 });
  });

  it('seleccionar columnas o filas completas no se amplía por celdas combinadas', () => {
    const wb = Workbook.empty();
    wb.selectRange({ r1: 0, c1: 0, r2: 1, c2: 4 });
    wb.mergeCells();
    wb.selectRange({ r1: 0, c1: 2, r2: MAX_ROWS - 1, c2: 2 });
    expect(wb.selection.range).toEqual({ r1: 0, c1: 2, r2: MAX_ROWS - 1, c2: 2 });
    wb.selectRange({ r1: 1, c1: 0, r2: 1, c2: 16383 });
    expect(wb.selection.range).toEqual({ r1: 1, c1: 0, r2: 1, c2: 16383 });
    wb.selectRange({ r1: 1, c1: 2, r2: 3, c2: 2 });
    expect(wb.selection.range).toEqual({ r1: 0, c1: 0, r2: 3, c2: 4 });
  });

  it('aplica estilos a columnas completas sin recorrer el millón de filas', () => {
    const wb = Workbook.empty();
    wb.selectRange({ r1: 0, c1: 1, r2: MAX_ROWS - 1, c2: 1 });
    wb.toggleStyle('italic');
    expect(wb.styleAt(500_000, 1).italic).toBe(true);
    expect(wb.meta.styles.size).toBe(0);
  });

  it('copia y pega ajustando referencias', () => {
    const wb = Workbook.empty();
    wb.setCellInput(0, 0, '1');
    wb.setCellInput(1, 0, '2');
    wb.setCellInput(0, 1, '=A1*10');
    wb.selectCell(0, 1);
    const { text } = wb.copy();
    wb.selectRange({ r1: 1, c1: 1, r2: 1, c2: 1 });
    wb.paste(text);
    expect(wb.getEditText(1, 1)).toBe('=A2*10');
    expect(wb.getValue(1, 1)).toBe(20);
  });

  it('pega texto externo en forma de tabla', () => {
    const wb = Workbook.empty();
    wb.selectCell(0, 0);
    wb.paste('a\tb\n1\t"x\ny"\n');
    expect(wb.getValue(0, 1)).toBe('b');
    expect(wb.getValue(1, 0)).toBe(1);
    expect(wb.getValue(1, 1)).toBe('x\ny');
  });

  it('rellena series y fórmulas', () => {
    const wb = Workbook.empty();
    wb.setCellInput(0, 0, '1');
    wb.setCellInput(1, 0, '3');
    wb.setCellInput(0, 1, '=A1*2');
    wb.setCellInput(0, 2, 'Item 1');
    wb.fill({ r1: 0, c1: 0, r2: 1, c2: 0 }, { r1: 0, c1: 0, r2: 4, c2: 0 });
    expect([2, 3, 4].map((r) => wb.getValue(r, 0))).toEqual([5, 7, 9]);
    wb.fill({ r1: 0, c1: 1, r2: 0, c2: 2 }, { r1: 0, c1: 1, r2: 2, c2: 2 });
    expect(wb.getEditText(2, 1)).toBe('=A3*2');
    expect(wb.getValue(2, 2)).toBe('Item 3');
    wb.setCellInput(10, 0, '=B11');
    wb.fill({ r1: 10, c1: 0, r2: 10, c2: 0 }, { r1: 8, c1: 0, r2: 10, c2: 0 });
    expect(wb.getEditText(8, 0)).toBe('=B9');
    wb.setCellInput(20, 0, '05/01/2024');
    wb.fill({ r1: 20, c1: 0, r2: 20, c2: 0 }, { r1: 20, c1: 0, r2: 22, c2: 0 });
    expect(wb.getDisplay(22, 0).text).toBe('07/01/2024');
  });

  it('gestiona hojas con deshacer', () => {
    const wb = Workbook.empty();
    wb.setCellInput(0, 0, '7');
    wb.addSheet();
    expect(wb.sheets.map((s) => s.name)).toEqual(['Hoja1', 'Hoja2']);
    wb.setCellInput(0, 0, '=Hoja1!A1*2');
    expect(wb.getValue(0, 0)).toBe(14);
    wb.renameSheet(0, 'Datos');
    expect(wb.getEditText(0, 0)).toBe('=Datos!A1*2');
    wb.removeSheet(0);
    expect(wb.getDisplay(0, 0).text).toBe('#REF!');
    wb.undo();
    expect(wb.sheets.length).toBe(2);
    expect(wb.getValue(0, 0, 1)).toBe(14);
  });

  it('serializa y restaura', () => {
    const wb = Workbook.empty();
    wb.setCellInput(0, 0, '10');
    wb.setCellInput(0, 1, '=A1/4');
    wb.selectCell(0, 1);
    wb.setNumFmt('0.00');
    wb.defineName('total', 'A1');
    wb.setCellInput(0, 2, '=total*2');
    const copy = Workbook.fromData(JSON.parse(JSON.stringify(wb.toData())));
    expect(copy.getDisplay(0, 1).text).toBe('2.50');
    expect(copy.getValue(0, 2)).toBe(20);
    expect(copy.listNames()).toEqual([{ name: 'total', expression: '=Hoja1!$A$1' }]);
  });

  it('Ctrl+flecha salta al borde de los datos', () => {
    const wb = Workbook.empty();
    for (let r = 0; r < 5; r++) wb.setCellInput(r, 0, String(r));
    wb.selectCell(0, 0);
    wb.jump(1, 0);
    expect(wb.selection.active).toEqual({ row: 4, col: 0 });
    wb.jump(1, 0);
    expect(wb.selection.active.row).toBe(MAX_ROWS - 1);
  });
});
