import {useState} from 'react';
import {Modal} from './Menu';
import {installEnvironment,installGuide} from './install';

export function InstallDialog({onClose,onInstall,canPrompt}:{onClose:()=>void;onInstall:()=>void;canPrompt:boolean}) {
  const environment=installEnvironment(navigator.userAgent,navigator.maxTouchPoints);
  const guide=installGuide(environment);
  const [message,setMessage]=useState('');
  const url=new URL(import.meta.env.BASE_URL,window.location.origin).href;
  return <Modal title="Instalar ZCalc" onClose={onClose} wide footer={<>
    <button onClick={onClose}>Seguir en el navegador</button>
    {canPrompt && <button className="primary" onClick={onInstall}>Instalar ahora</button>}
  </>}>
    {canPrompt ? <>
      <h3>ZCalc está lista para instalar</h3>
      <p>Tocá <b>Instalar ahora</b> para abrir la confirmación del navegador. No necesitás buscar la opción en el menú.</p>
    </> : <>
      <h3>{guide.heading}</h3>
      {environment.browser==='chromium' && environment.platform!=='ios' && <p className="hint" role="status" aria-label="Estado de instalación">
        El navegador todavía no ofreció el instalador directo. Cuando esté disponible aparecerá aquí el botón
        «Instalar ahora». Si ya instalaste ZCalc, abrila desde su ícono. En modo incógnito no se puede instalar.
      </p>}
      <ol className="install-steps">{guide.steps.map(step=><li key={step}>{step}</li>)}</ol>
      <p className="hint">{guide.note}</p>
    </>}
    <label className="field">Enlace de ZCalc
      <input readOnly value={url} onFocus={e=>e.currentTarget.select()} />
    </label>
    <button onClick={()=>{
      if(!navigator.clipboard?.writeText) {setMessage('Seleccioná el enlace de arriba y copialo.');return;}
      void navigator.clipboard.writeText(url).then(()=>setMessage('Enlace copiado.'),()=>setMessage('Seleccioná el enlace de arriba y copialo.'));
    }}>Copiar enlace</button>
    <p className="hint" role="status">{message}</p>
    {guide.links?.map(link=><p key={link.href}><a href={link.href} target="_blank" rel="noopener noreferrer">{link.label} ↗</a></p>)}
    {environment.platform==='linux' && <section>
      <h3>Integración con rofi y dmenu (i3)</h3>
      <p>El instalador por usuario agrega un acceso ZCalc para <code>rofi -show drun</code> y un comando
        <code> zcalc</code> para <code>dmenu_run</code> o <code>rofi -show run</code>.
        Reutiliza el acceso de Chrome si ya instalaste la app.</p>
      <p><a href={`${import.meta.env.BASE_URL}linux/install-zcalc.py`} download="install-zcalc.py">Descargar integración para Linux</a></p>
      <p className="hint">Revisá el archivo y ejecutalo con <code>python3 install-zcalc.py</code>, sin sudo.
        No cambia tu configuración de i3, PATH ni aplicaciones predeterminadas. Si ~/.local/bin no está
        en el PATH de la sesión, muestra cómo agregarlo. Para quitarlo: <code>python3 install-zcalc.py --uninstall</code>.</p>
    </section>}
    <p className="hint">Los documentos siguen guardándose en el navegador y perfil donde trabajás: abrir otro navegador no los traslada. Guardá tus archivos antes de cambiar. Sin conexión funciona después de la primera carga completa; instalar no reemplaza una copia de seguridad de tus archivos.</p>
  </Modal>;
}
