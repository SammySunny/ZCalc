export interface InstallEnvironment {
  browser: 'firefox' | 'chromium' | 'safari' | 'other';
  platform: 'windows' | 'linux' | 'mac' | 'android' | 'ios' | 'other';
}

export function installEnvironment(ua: string, touchPoints=0): InstallEnvironment {
  const platform=/iPhone|iPad|iPod/i.test(ua) || (/Macintosh/i.test(ua) && touchPoints>1)?'ios'
    : /Android/i.test(ua)?'android'
    : /Windows/i.test(ua)?'windows'
    : /Macintosh|Mac OS X/i.test(ua)?'mac'
    : /Linux/i.test(ua)?'linux':'other';
  const browser=/Firefox|FxiOS/i.test(ua)?'firefox'
    : /Chrome|Chromium|Edg|CriOS/i.test(ua)?'chromium'
    : /Safari/i.test(ua)?'safari':'other';
  return {browser,platform};
}

export function isStandalone():boolean {
  return window.matchMedia('(display-mode: standalone)').matches ||
    window.matchMedia('(display-mode: window-controls-overlay)').matches ||
    (navigator as Navigator & {standalone?:boolean}).standalone===true;
}

export interface InstallGuide {
  heading: string;
  steps: string[];
  note: string;
  links?: {label:string;href:string}[];
}

export function installGuide({browser,platform}:InstallEnvironment):InstallGuide {
  if(platform==='ios') return {
    heading:'Instalar en iPhone o iPad',
    steps:['Abrí Compartir en el navegador.','Elegí «Añadir a pantalla de inicio» y confirmá el nombre ZCalc.','Si esa opción no aparece, abrí este enlace en Safari y repetí los pasos.'],
    note:'iOS no permite que el botón de una página abra por sí mismo el instalador. La confirmación se hace desde el navegador.',
  };
  if(platform==='android') return {
    heading:browser==='firefox'?'Instalar desde Firefox en Android':'Instalar en Android',
    steps:['Abrí el menú ⋮ del navegador.','En Chrome, tocá «Instalar y crear acceso directo» y luego «Instalar». En otras versiones puede llamarse «Instalar app» o «Añadir a pantalla de inicio».','Confirmá: ZCalc quedará accesible desde la pantalla de inicio.'],
    note:'El texto de la opción y si se crea una app o un acceso directo dependen del navegador y de Android.',
    links:browser==='firefox'?[{label:'Ayuda de Mozilla para Android',href:'https://support.mozilla.org/en-US/kb/use-web-apps-firefox-android'}]:undefined,
  };
  if(browser==='firefox' && platform==='windows') return {
    heading:'Instalar desde Firefox en Windows',
    steps:['Buscá el botón de aplicaciones web en la barra de direcciones de Firefox.','Usalo para agregar ZCalc como aplicación; Firefox crea una ventana propia y un acceso en Inicio/barra de tareas.','Si el botón no aparece, revisá que Firefox esté actualizado. También podés instalar ZCalc desde Chrome o Edge.'],
    note:'Firefox ofrece esta función en Windows desde la versión 143; las versiones de Microsoft Store la incorporan desde la 150. El sitio no puede pulsar ese botón por vos.',
    links:[{label:'Instrucciones oficiales de Mozilla',href:'https://support.mozilla.org/en-US/kb/web-apps-firefox-windows'}],
  };
  if(browser==='firefox') return {
    heading:`Instalar desde Firefox${platform==='linux'?' en Linux':platform==='mac'?' en macOS':''}`,
    steps:['Si tu versión de Firefox muestra un botón de aplicaciones web en la barra de direcciones, usalo para instalar ZCalc.','Si no aparece, podés abrir este mismo enlace en Chrome, Chromium o Edge y elegir «Instalar ZCalc».','Si preferís seguir con Firefox, la alternativa es PWAsForFirefox: requiere una extensión y un programa complementario instalado en el equipo.'],
    note:'La app funciona en una pestaña de Firefox sin instalar nada. En las versiones sin instalación nativa, una página no puede crear una app de escritorio por sí sola. La extensión es de terceros y su instalación es opcional.',
    links:[
      {label:'PWAsForFirefox en Mozilla Add-ons',href:'https://addons.mozilla.org/firefox/addon/pwas-for-firefox/'},
      {label:'Requisitos e instalación de PWAsForFirefox',href:'https://pwasforfirefox.filips.si/installation/requirements/'},
    ],
  };
  if(browser==='safari' && platform==='mac') return {
    heading:'Instalar en macOS con Safari',
    steps:['Abrí Archivo → Añadir al Dock, si tu versión de Safari lo permite.','Elegí el nombre ZCalc y confirmá.'],
    note:'Si la opción no está disponible, podés usar Chrome o Edge, o continuar en una pestaña.',
  };
  return {
    heading:'Instalar ZCalc en este dispositivo',
    steps:['Usá el icono de instalación de la barra de direcciones o el menú del navegador.','Buscá «Instalar ZCalc», «Instalar esta página como aplicación» o una opción similar.','Confirmá para crear el acceso en tu equipo.'],
    note:'Si no aparece la opción, esperá a que termine la primera carga o probá con Chrome o Edge. Podés seguir usando ZCalc en esta pestaña.',
  };
}
