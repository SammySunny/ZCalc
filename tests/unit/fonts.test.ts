import {describe,expect,it} from 'vitest';
import {fontStack} from '../../src/ui/fonts';
import {fontFor} from '../../src/grid/renderer';

describe('resolución de fuentes',()=>{
  it('no fuerza todas las familias a una misma sans serif',()=>{
    expect(fontStack('Cambria')).toBe('"Cambria", "Caladea", serif');
    expect(fontStack('Calibri')).toBe('"Calibri", "Carlito", sans-serif');
    expect(fontStack('Consolas')).toBe('"Consolas", "Cousine", monospace');
  });
  it('mantiene las fuentes libres elegidas sin duplicar familias',()=>{
    expect(fontStack('Tinos')).toBe('"Tinos", serif');
    expect(fontStack('Cousine')).toBe('"Cousine", monospace');
  });
  it('Canvas y editor reciben familia, negrita, cursiva y zoom',()=>{
    expect(fontFor({fontFamily:'Cambria',fontSize:12,bold:true,italic:true},1.5))
      .toBe('italic bold 24.00px "Cambria", "Caladea", serif');
  });
});
