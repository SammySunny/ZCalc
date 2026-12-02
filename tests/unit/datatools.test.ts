import { describe, expect, it } from 'vitest';
import { Workbook } from '../../src/engine/workbook';
import { cellKey } from '../../src/engine/types';
import { ValidationError } from '../../src/engine/validation';
import { currentRegion } from '../../src/engine/datatools';
import { Layout } from '../../src/grid/layout';

function table(): Workbook {
  const wb = Workbook.empty();
  const rows = [
    ['Nombre', 'Edad', 'Ciudad', 'Doble'],
    ['carla', '34', 'Rosario', '=B2*2'],
    ['Ana', '28', 'Córdoba', '=B3*2'],
    ['Bruno', '', 'Rosario', '=B4*2'],
    ['ana', '41', 'Mendoza', '=B5*2'],
  ];
  rows.forEach((r, i) => r.forEach((v, j) => wb.setCellInput(i, j, v)));
  wb.selectRange({ r1: 0, c1: 0, r2: 0, c2: 3 });
  wb.toggleStyle('bold');
  wb.selectCell(2, 0);
  wb.setStyleProp('fill', '#FFFF00');
  return wb;
}

const col = (wb: Workbook, c: number, from = 1, to = 4) => Array.from({ length: to - from + 1 }, (_, i) => wb.getValue(from + i, c));

describe('ordenar', () => {
  it('detecta la región y el encabezado', () => {
    const wb = table();
    expect(currentRegion(wb, 2, 1)).toEqual({ r1: 0, c1: 0, r2: 4, c2: 3 });
    expect(wb.detectHeader({ r1: 0, c1: 0, r2: 4, c2: 3 })).toBe(true);
  });

  it('ordena texto sin distinguir mayúsculas, conserva formato y ajusta fórmulas', () => {
    const wb = table();
    wb.sort({ r1: 0, c1: 0, r2: 4, c2: 3 }, [{ col: 0, desc: false }], true);
    expect(col(wb, 0)).toEqual(['Ana', 'ana', 'Bruno', 'carla']);
    expect(wb.getEditText(1, 3)).toBe('=B2*2');
    expect(col(wb, 3)).toEqual([56, 82, 0, 68]);
    expect(wb.meta.styles.get(cellKey(1, 0))?.fill).toBe('#FFFF00');
    expect(wb.meta.styles.get(cellKey(0, 0))?.bold).toBe(true);
    wb.undo();
    expect(col(wb, 0)).toEqual(['carla', 'Ana', 'Bruno', 'ana']);
  });

  it('las celdas vacías quedan al final en ambos sentidos; varios criterios', () => {
    const wb = table();
    wb.sort({ r1: 0, c1: 0, r2: 4, c2: 3 }, [{ col: 1, desc: true }], true);
    expect(col(wb, 1)).toEqual([41, 34, 28, null]);
    wb.sort({ r1: 0, c1: 0, r2: 4, c2: 3 }, [{ col: 2, desc: false }, { col: 1, desc: true }], true);
    expect(col(wb, 0)).toEqual(['Ana', 'ana', 'carla', 'Bruno']);
  });

  it('se niega a ordenar con celdas combinadas', () => {
    const wb = table();
    wb.selectRange({ r1: 2, c1: 0, r2: 3, c2: 0 });
    wb.mergeCells();
    expect(() => wb.sort({ r1: 0, c1: 0, r2: 4, c2: 3 }, [{ col: 1, desc: false }], true)).toThrow(/combinadas/);
  });
});

describe('quitar duplicados', () => {
  it('compara sin distinguir mayúsculas y conserva la primera aparición', () => {
    const wb = table();
    const removed = wb.removeDuplicates({ r1: 0, c1: 0, r2: 4, c2: 3 }, [0], true);
    expect(removed).toBe(1);
    expect(col(wb, 0)).toEqual(['carla', 'Ana', 'Bruno', null]);
    expect(wb.getEditText(3, 3)).toBe('=B4*2');
    expect(wb.getValue(4, 3)).toBeNull();
  });
});

describe('filtros', () => {
  it('la geometría de la grilla excluye filas y columnas ocultas, también con paneles fijos', () => {
    const wb=table();
    wb.setHidden('row',1,2,true);
    wb.setHidden('col',1,1,true);
    wb.setFreeze(1,1);
    const l=new Layout(wb.meta,1,900,600,0,0);
    expect(l.rowAt(l.headerH+22+11)).toBe(3);
    expect(l.colAt(l.headerW+90+45)).toBe(2);
    expect(l.rows.sizeOf(1)).toBe(0);
    expect(l.cols.sizeOf(1)).toBe(0);
  });
  it('compara fechas cronológicamente, no como texto', () => {
    const wb=Workbook.empty();
    wb.paste('Fecha\n31/12/2025\n02/01/2026');
    wb.selectCell(0,0);
    wb.toggleFilter();
    wb.setFilterCriterion(0,{condition:{op:'greaterThanOrEqual',value1:'01/01/2026'}});
    expect([...wb.meta.filter!.hidden]).toEqual([1]);
  });
  it('filtra por valores y por condición, y la navegación salta lo oculto', () => {
    const wb = table();
    wb.selectCell(1, 0);
    wb.toggleFilter();
    expect(wb.meta.filter?.range).toEqual({ r1: 0, c1: 0, r2: 4, c2: 3 });
    expect(wb.filterValues(2)).toEqual({ values: ['Córdoba', 'Mendoza', 'Rosario'], hasBlank: false });
    wb.setFilterCriterion(2, { values: ['Rosario'] });
    expect([...wb.meta.filter!.hidden].sort()).toEqual([2, 4]);
    expect(wb.filterValues(1)).toEqual({ values: ['34'], hasBlank: true });
    wb.selectCell(1, 0);
    wb.move(1, 0);
    expect(wb.selection.active.row).toBe(3);
    wb.selectRange({ r1: 0, c1: 0, r2: 4, c2: 0 });
    expect(wb.copy().text).toBe('Nombre\ncarla\nBruno');
    wb.selectRange({ r1: 1, c1: 1, r2: 4, c2: 1 });
    expect(wb.stats()?.count).toBe(1);
    wb.setFilterCriterion(1, { condition: { op: 'greaterThan', value1: '30' } });
    expect([...wb.meta.filter!.hidden].sort()).toEqual([2, 3, 4]);
    wb.clearFilterCriteria();
    expect(wb.meta.filter!.hidden.size).toBe(0);
    wb.undo();
    expect(wb.meta.filter!.hidden.size).toBe(3);
    wb.toggleFilter();
    expect(wb.meta.filter).toBeNull();
  });

  it('borrar contenido con filtro afecta solo a las filas visibles', () => {
    const wb = table();
    wb.selectCell(1, 0);
    wb.toggleFilter();
    wb.setFilterCriterion(2, { values: ['Rosario'] });
    wb.clearContents({ r1: 1, c1: 0, r2: 4, c2: 0 });
    expect(col(wb, 0)).toEqual([null, 'Ana', null, 'ana']);
  });

  it('ocultar y mostrar filas y columnas; se desplazan al insertar', () => {
    const wb = table();
    wb.setHidden('row', 2, 3, true);
    wb.setHidden('col', 1, 1, true);
    wb.selectCell(1, 0);
    wb.move(1, 0);
    expect(wb.selection.active.row).toBe(4);
    wb.move(0, 1);
    expect(wb.selection.active.col).toBe(2);
    wb.insert('row', 0, 1);
    expect([...wb.meta.hiddenRows].sort()).toEqual([3, 4]);
    wb.setHidden('row', 0, 100, false);
    expect(wb.meta.hiddenRows.size).toBe(0);
    const back = Workbook.fromData(JSON.parse(JSON.stringify(wb.toData())));
    expect([...back.meta.hiddenCols]).toEqual([1]);
  });
});

describe('validación de datos', () => {
  it('respeta permitir vacías y valida todas las celdas al usar Ctrl+Enter', () => {
    const wb = Workbook.empty();
    wb.setValidation({id:'n',range:{r1:1,c1:0,r2:1,c2:0},type:'whole',operator:'greaterThan',value1:'10',allowBlank:false,showDropdown:false,errorStyle:'stop'});
    wb.selectRange({r1:0,c1:0,r2:1,c2:0});
    wb.beginEdit({text:'3'});
    expect(()=>wb.commitEdit('none',true)).toThrow(ValidationError);
    expect(wb.getValue(0,0)).toBeNull();
    expect(wb.getValue(1,0)).toBeNull();
    wb.cancelEdit();
    wb.setCellInput(1,0,'20');
    wb.selectCell(1,0);
    wb.beginEdit({text:''});
    expect(()=>wb.commitEdit('none')).toThrow(ValidationError);
    expect(wb.getValue(1,0)).toBe(20);
  });
  it('rechaza valores fuera de la lista y deja la edición abierta', () => {
    const wb = table();
    wb.setValidation({ id: 'v', range: { r1: 1, c1: 2, r2: 10, c2: 2 }, type: 'list', list: 'Rosario, Córdoba,Mendoza', allowBlank: true, showDropdown: true, errorStyle: 'stop' });
    wb.selectCell(1, 2);
    wb.beginEdit({ text: 'córdoba' });
    wb.commitEdit('down');
    expect(wb.getValue(1, 2)).toBe('córdoba');
    wb.selectCell(1, 2);
    wb.beginEdit({ text: 'Salta' });
    expect(() => wb.commitEdit('down')).toThrow(ValidationError);
    expect(wb.getValue(1, 2)).toBe('córdoba');
    expect(wb.edit?.text).toBe('Salta');
    wb.commitEdit('down', false, true);
    expect(wb.getValue(1, 2)).toBe('Salta');
  });

  it('números enteros, fechas y longitud de texto; listas desde un rango', () => {
    const wb = table();
    wb.setValidation({ id: 'a', range: { r1: 1, c1: 1, r2: 9, c2: 1 }, type: 'whole', operator: 'between', value1: '18', value2: '99', allowBlank: true, showDropdown: false, errorStyle: 'stop' });
    for (const [text, ok] of [['50', true], ['17', false], ['20.5', false], ['abc', false]] as const) {
      wb.selectCell(2, 1);
      wb.beginEdit({ text });
      if (ok) wb.commitEdit('none');
      else {
        expect(() => wb.commitEdit('none')).toThrow(ValidationError);
        wb.cancelEdit();
      }
    }
    wb.setValidation({ id: 'b', range: { r1: 10, c1: 0, r2: 10, c2: 0 }, type: 'date', operator: 'greaterThanOrEqual', value1: '01/01/2026', allowBlank: true, showDropdown: false, errorStyle: 'warning' });
    wb.selectCell(10, 0);
    wb.beginEdit({ text: '31/12/2025' });
    expect(() => wb.commitEdit('none')).toThrow(ValidationError);
    wb.beginEdit({ text: '02/01/2026' });
    wb.commitEdit('none');
    wb.setValidation({ id: 'c', range: { r1: 11, c1: 0, r2: 11, c2: 0 }, type: 'textLength', operator: 'lessThanOrEqual', value1: '3', allowBlank: true, showDropdown: false, errorStyle: 'stop' });
    wb.selectCell(11, 0);
    wb.beginEdit({ text: 'abcd' });
    expect(() => wb.commitEdit('none')).toThrow(ValidationError);
    wb.cancelEdit();
    wb.setValidation({ id: 'd', range: { r1: 12, c1: 0, r2: 12, c2: 0 }, type: 'list', list: '=$C$2:$C$5', allowBlank: true, showDropdown: true, errorStyle: 'stop' });
    wb.selectCell(12, 0);
    wb.beginEdit({ text: 'Mendoza' });
    wb.commitEdit('none');
    expect(wb.getValue(12, 0)).toBe('Mendoza');
    wb.insert('row', 0, 2);
    expect(wb.validationAt(14, 0)?.id).toBe('d');
  });
});
