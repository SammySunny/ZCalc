import {describe,expect,it} from 'vitest';
import {Workbook} from '../../src/engine/workbook';
import {hasUnsavedChanges} from '../../src/engine/lifecycle';

describe('cierre y cambios pendientes',()=>{
  it('la planilla nueva y una edición sin cambios no necesitan confirmación',()=>{
    expect(hasUnsavedChanges(null,0)).toBe(false);
    const wb=Workbook.empty();
    expect(hasUnsavedChanges(wb,0)).toBe(false);
    wb.beginEdit();
    expect(hasUnsavedChanges(wb,0)).toBe(false);
  });
  it('incluye datos, formato y escritura todavía sin confirmar',()=>{
    const wb=Workbook.empty();
    wb.beginEdit({text:'Todavía escribiendo'});
    expect(hasUnsavedChanges(wb,0)).toBe(true);
    wb.cancelEdit();
    expect(hasUnsavedChanges(wb,0)).toBe(false);
    wb.setCellInput(0,0,'dato');
    expect(hasUnsavedChanges(wb,0)).toBe(true);
    const saved=wb.docVersion;
    expect(hasUnsavedChanges(wb,saved)).toBe(false);
    wb.toggleStyle('bold');
    expect(hasUnsavedChanges(wb,saved)).toBe(true);
  });
});
