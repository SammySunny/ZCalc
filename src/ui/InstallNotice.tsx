import { useState } from 'react';

const DISMISS_KEY='zcalc-install-notice-dismissed';
const REMIND_AFTER=7*24*60*60*1000;

export function shouldShowInstallNotice(dismissedAt: string | null, now=Date.now()): boolean {
  if(!dismissedAt) return true;
  const date=Number(dismissedAt);
  return !Number.isFinite(date) || date<=0 || now-date>=REMIND_AFTER;
}

/** Aviso no modal: se puede cerrar sin impedir trabajar. Instalar sigue en la cabecera. */
export function InstallNotice({onInstall,canPrompt}:{onInstall:()=>void;canPrompt:boolean}) {
  const [visible,setVisible]=useState(() => {
    try { return shouldShowInstallNotice(localStorage.getItem(DISMISS_KEY)); }
    catch { return true; }
  });
  if(!visible) return null;
  return <aside className="install-notice" aria-label="Instalación de ZCalc">
    <div><b>Instalá ZCalc</b><span>{canPrompt ? 'Instalación lista para confirmar.' : 'Opciones para tu dispositivo.'}</span></div>
    <button type="button" className="install-notice-action" onClick={onInstall}>Instalar app</button>
    <button type="button" className="install-notice-close" aria-label="Cerrar aviso de instalación"
      onClick={() => {
        setVisible(false);
        try { localStorage.setItem(DISMISS_KEY,String(Date.now())); } catch { /* sesión sin almacenamiento */ }
      }}>×</button>
  </aside>;
}
