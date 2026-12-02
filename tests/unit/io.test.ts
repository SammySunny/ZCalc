import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/engine/workbook';
import { cellKey } from '../../src/engine/types';
import { exportXlsx, importXlsx } from '../../src/io/xlsx';
import { exportCsv, exportOds, importCsv, importWithSheetJS } from '../../src/io/sheetjs';
import { fromXlColor } from '../../src/io/colors';

function sample(): Workbook {
  const wb = Workbook.empty();
  wb.setCellInput(0, 0, 'Producto');
  wb.setCellInput(0, 1, 'Precio');
  wb.setCellInput(1, 0, 'Café');
  wb.setCellInput(1, 1, '1500.5');
  wb.setCellInput(2, 0, "'00123");
  wb.setCellInput(2, 1, '=B2*2');
  wb.setCellInput(3, 1, '=XLOOKUP("Café",A2:A3,B2:B3)');
  wb.setCellInput(4, 1, '05/01/2024');
  wb.setCellInput(5, 0, '=1/0');
  wb.selectRange({ r1: 0, c1: 0, r2: 0, c2: 1 });
  wb.toggleStyle('bold');
  wb.setStyleProp('fill', '#FFC000');
  wb.applyBorders('all');
  wb.selectCell(1, 1);
  wb.setNumFmt('#,##0.00');
  wb.selectRange({ r1: 7, c1: 0, r2: 8, c2: 2 });
  wb.mergeCells();
  wb.setSizes('col', [0], 150);
  wb.setSizes('row', [0], 30);
  wb.setFreeze(1, 0);
  wb.defineName('precio', 'B2');
  wb.setCondFormats([
    { id: 'a', range: { r1: 1, c1: 1, r2: 3, c2: 1 }, type: 'cellIs', operator: 'greaterThan', value1: '2000', style: { fill: '#FFC7CE', color: '#9C0006' } },
  ]);
  wb.addSheet('Otra hoja');
  wb.setCellInput(0, 0, "='Hoja1'!B2+1");
  return wb;
}

describe('xlsx', () => {
  it('conserva la fuente original en el archivo aunque la pantalla use una alternativa libre', async () => {
    const wb=Workbook.empty();
    wb.setCellInput(0,0,'Fuente de prueba');
    wb.setStyleProp('fontFamily','Cambria');
    const back=Workbook.fromData(await importXlsx(await exportXlsx(wb)));
    expect(back.styleAt(0,0).fontFamily).toBe('Cambria');
  });
  it('ExcelJS también reconoce las validaciones exportadas (comprobación independiente)', async () => {
    const {default: ExcelJS}=await import('exceljs');
    const wb=Workbook.empty();
    wb.setValidation({id:'n',range:{r1:0,c1:0,r2:2,c2:0},type:'whole',operator:'between',value1:'1',value2:'10',allowBlank:true,showDropdown:false,errorStyle:'stop'});
    const xl=new ExcelJS.Workbook();
    await xl.xlsx.load(await exportXlsx(wb));
    expect(xl.worksheets[0].getCell('A2').dataValidation).toMatchObject({type:'whole',formulae:[1,10],allowBlank:true});
  });
  it('validaciones de columna completa mantienen fórmulas sin expandirse a un millón de celdas', async () => {
    const wb=Workbook.empty();
    wb.setValidation({id:'n',range:{r1:0,c1:0,r2:1048575,c2:0},type:'whole',operator:'greaterThan',value1:'=$C$1',allowBlank:false,showDropdown:false,errorStyle:'stop'});
    wb.setValidation({id:'d',range:{r1:0,c1:1,r2:5,c2:1},type:'date',operator:'greaterThan',value1:'=TODAY()',allowBlank:true,showDropdown:false,errorStyle:'warning'});
    const back=Workbook.fromData(await importXlsx(await exportXlsx(wb)));
    expect(back.meta.validations).toHaveLength(2);
    expect(back.validationAt(999999,0)).toMatchObject({value1:'=$C$1',allowBlank:false,showDropdown:false});
    expect(back.validationAt(2,1)).toMatchObject({value1:'=TODAY()'});
  });
  it('mantiene filtros numéricos con formato y condiciones de texto con caracteres especiales', async () => {
    const wb = Workbook.empty();
    wb.paste('Nombre\tMonto\nA&B\t1500.5\nZeta\t30\nA&B\t1500.5');
    wb.selectRange({r1:1,c1:1,r2:3,c2:1});
    wb.setNumFmt('#,##0.00');
    wb.selectCell(0,0);
    wb.toggleFilter();
    wb.setFilterCriterion(1,{values:['1,500.50']});
    wb.setFilterCriterion(0,{condition:{op:'contains',value1:'&'}});
    const copy = Workbook.fromData(await importXlsx(await exportXlsx(wb)));
    expect(copy.meta.filter?.criteria).toEqual(wb.meta.filter?.criteria);
    copy.reapplyFilter();
    expect([...copy.meta.filter!.hidden]).toEqual([2]);
  });
  it('conserva filas ocultas, autofiltro y validaciones de lista, números y fechas', async () => {
    const wb = sample();
    wb.setActiveSheet(0);
    wb.selectRange({ r1: 0, c1: 0, r2: 4, c2: 1 });
    wb.toggleFilter();
    wb.setFilterCriterion(0, {values:['Café']});
    wb.setHidden('col', 2, 2, true);
    wb.setHidden('row', 10, 10, true);
    wb.setValidation({id:'l', range:{r1:12,c1:0,r2:15,c2:0},type:'list',list:'Sí,No',allowBlank:true,showDropdown:true,errorStyle:'stop'});
    wb.setValidation({id:'n', range:{r1:12,c1:1,r2:15,c2:1},type:'whole',operator:'between',value1:'1',value2:'10',allowBlank:true,showDropdown:false,errorStyle:'warning'});
    wb.setValidation({id:'d', range:{r1:12,c1:2,r2:15,c2:2},type:'date',operator:'greaterThanOrEqual',value1:'01/01/2026',allowBlank:true,showDropdown:false,errorStyle:'stop'});
    const back = Workbook.fromData(await importXlsx(await exportXlsx(wb)));
    expect(back.meta.filter?.range).toEqual(wb.meta.filter?.range);
    expect([...back.meta.filter!.hidden]).toEqual([...wb.meta.filter!.hidden]);
    expect(back.meta.filter!.criteria).toEqual(wb.meta.filter!.criteria);
    expect([...back.meta.hiddenRows]).toContain(10);
    expect([...back.meta.hiddenCols]).toEqual([2]);
    expect(back.validationAt(13,0)).toMatchObject({type:'list',list:'Sí,No'});
    expect(back.validationAt(13,1)).toMatchObject({type:'whole',value1:'1',value2:'10',errorStyle:'warning'});
    expect(back.validationAt(13,2)).toMatchObject({type:'date',value1:'01/01/2026'});
    back.reapplyFilter();
    expect([...back.meta.filter!.hidden]).toEqual([...wb.meta.filter!.hidden]);
  });
  it('ida y vuelta conserva datos, fórmulas y formato', async () => {
    const wb = sample();
    const buf = await exportXlsx(wb);
    const data = await importXlsx(buf);
    const back = Workbook.fromData(data);
    expect(back.sheets.map((s) => s.name)).toEqual(['Hoja1', 'Otra hoja']);
    expect(back.getValue(0, 0, 0)).toBe('Producto');
    expect(back.getValue(2, 0, 0)).toBe('00123');
    expect(back.getEditText(2, 1, 0)).toBe('=B2*2');
    expect(back.getValue(2, 1, 0)).toBe(3001);
    expect(back.getEditText(3, 1, 0)).toBe('=XLOOKUP("Café",A2:A3,B2:B3)');
    expect(back.getValue(3, 1, 0)).toBe(1500.5);
    expect(back.getDisplay(4, 1, 0).text).toBe('05/01/2024');
    expect(back.getDisplay(1, 1, 0).text).toBe('1,500.50');
    expect(back.getDisplay(5, 0, 0).text).toBe('#DIV/0!');
    expect(back.getValue(0, 0, 1)).toBe(1501.5);
    const m = back.sheets[0];
    expect(m.styles.get(cellKey(0, 0))).toMatchObject({ bold: true, fill: '#FFC000' });
    expect(m.styles.get(cellKey(0, 1))?.border?.bottom?.style).toBe('thin');
    expect(m.merges).toEqual([{ r1: 7, c1: 0, r2: 8, c2: 2 }]);
    expect(m.colWidths.get(0)).toBe(150);
    expect(m.rowHeights.get(0)).toBe(30);
    expect(m.freeze).toEqual({ rows: 1, cols: 0 });
    expect(m.condFormats[0]).toMatchObject({ type: 'cellIs', operator: 'greaterThan', value1: '2000', style: { fill: '#FFC7CE' } });
    expect(back.listNames()).toEqual([{ name: 'precio', expression: '=Hoja1!$B$2' }]);
  });

  it('convierte colores de tema con matiz', () => {
    expect(fromXlColor({ theme: 4 })).toBe('#4472C4');
    expect(fromXlColor({ argb: 'FF112233' })).toBe('#112233');
    expect(fromXlColor({ theme: 0, tint: -0.5 })).toBe('#808080');
  });
});

describe('ods', () => {
  it('ida y vuelta conserva datos y fórmulas', () => {
    const wb = sample();
    const data = importWithSheetJS(exportOds(wb));
    const back = Workbook.fromData(data);
    expect(back.sheets.map((s) => s.name)).toEqual(['Hoja1', 'Otra hoja']);
    expect(back.getValue(1, 0)).toBe('Café');
    expect(back.getValue(2, 0)).toBe('00123');
    expect(back.getEditText(2, 1)).toBe('=B2*2');
    expect(back.getValue(2, 1)).toBe(3001);
    expect(back.getValue(0, 0, 1)).toBe(1501.5);
    expect(back.sheets[0].merges).toEqual([{ r1: 7, c1: 0, r2: 8, c2: 2 }]);
  });
});

describe('impresión / PDF', () => {
  it('genera HTML con formato, combinaciones y valores calculados', async () => {
    const { buildPrintHtml } = await import('../../src/io/print');
    const wb = sample();
    const html = buildPrintHtml(wb, { allSheets: true, grid: true, title: 'Informe <1>' });
    expect(html).toContain('<title>Informe &lt;1&gt;</title>');
    expect(html).toContain('font-weight:bold');
    expect(html).toContain('background:#FFC000');
    expect(html).toContain('rowspan="2" colspan="3"');
    expect(html).toContain('>1,500.50<');
    expect(html).toContain('>#DIV/0!<');
    expect(html.match(/<section>/g)?.length).toBe(2);
  });
});

describe('csv', () => {
  it('exporta la hoja activa e importa con ; y coma decimal', () => {
    const wb = sample();
    wb.setActiveSheet(0);
    const text = new TextDecoder('utf-8', { ignoreBOM: true }).decode(exportCsv(wb));
    expect(text.startsWith('\uFEFFProducto,Precio')).toBe(true);
    expect(text).toContain('Café,"1,500.50"');
    const csv = new TextEncoder().encode('Nombre;Monto;Fecha\n"Pérez; Juan";1.234,56;05/01/2024\n').buffer as ArrayBuffer;
    const back = Workbook.fromData(importCsv(csv, 'datos.csv'));
    expect(back.sheets[0].name).toBe('datos');
    expect(back.getValue(1, 0)).toBe('Pérez; Juan');
    expect(back.getValue(1, 1)).toBe(1234.56);
    expect(back.getValue(1, 2)).toBe(45296);
  });
});
