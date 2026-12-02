import {describe,expect,it} from 'vitest';
import {shouldShowInstallNotice} from '../../src/ui/InstallNotice';

describe('aviso de instalación no intrusivo',() => {
  it('se muestra al principio, recuerda el cierre una semana y tolera datos inválidos',() => {
    const now=Date.now();
    expect(shouldShowInstallNotice(null,now)).toBe(true);
    expect(shouldShowInstallNotice(String(now),now)).toBe(false);
    expect(shouldShowInstallNotice(String(now-6*86400000),now)).toBe(false);
    expect(shouldShowInstallNotice(String(now-7*86400000),now)).toBe(true);
    expect(shouldShowInstallNotice('incorrecto',now)).toBe(true);
  });
});
