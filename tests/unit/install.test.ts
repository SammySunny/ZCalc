import {describe,expect,it} from 'vitest';
import {installEnvironment,installGuide} from '../../src/ui/install';

describe('guía de instalación',()=>{
  it('identifica Firefox Windows, Linux, Android e iOS sin confundirlos con Chrome',()=>{
    expect(installEnvironment('Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:158.0) Gecko/20100101 Firefox/158.0')).toEqual({browser:'firefox',platform:'windows'});
    expect(installEnvironment('Mozilla/5.0 (X11; Linux x86_64; rv:158.0) Gecko/20100101 Firefox/158.0')).toEqual({browser:'firefox',platform:'linux'});
    expect(installEnvironment('Mozilla/5.0 (Android 16; Mobile; rv:158.0) Gecko/158.0 Firefox/158.0')).toEqual({browser:'firefox',platform:'android'});
    expect(installEnvironment('Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) AppleWebKit/605 FxiOS/140 Mobile Safari/605')).toEqual({browser:'firefox',platform:'ios'});
    expect(installEnvironment('Mozilla/5.0 (Macintosh; Intel Mac OS X) AppleWebKit Safari/605',5)).toEqual({browser:'safari',platform:'ios'});
  });
  it('no promete instalación nativa desde JavaScript en Firefox',()=>{
    const linux=installGuide({browser:'firefox',platform:'linux'});
    expect(linux.note).toContain('no puede crear una app de escritorio');
    expect(linux.steps.join(' ')).toContain('programa complementario');
    const win=installGuide({browser:'firefox',platform:'windows'});
    expect(win.note).toContain('143');
    expect(win.note).toContain('150');
  });
  it('da pasos para Android e iOS',()=>{
    expect(installGuide({browser:'firefox',platform:'android'}).steps.join(' ')).toContain('pantalla de inicio');
    expect(installGuide({browser:'firefox',platform:'ios'}).steps.join(' ')).toContain('Safari');
  });
});
