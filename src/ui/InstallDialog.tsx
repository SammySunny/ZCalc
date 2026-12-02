import {useState} from 'react';
import {Modal} from './Menu';
import {installEnvironment,installGuide} from './install';

export function InstallDialog({onClose,onInstall,canPrompt}:{onClose:()=>void;onInstall:()=>void;canPrompt:boolean}) {
  const guide=installGuide(installEnvironment(navigator.userAgent,navigator.maxTouchPoints));
  const [message,setMessage]=useState('');
  const url=new URL(import.meta.env.BASE_URL,window.location.origin).href;
  return <Modal title="Instalar ZCalc" onClose={onClose} wide footer={<>
    <button onClick={onClose}>Seguir en el navegador</button>
    {canPrompt && <button className="primary" onClick={onInstall}>Instalar ahora</button>}
  </>}>
    <h3>{guide.heading}</h3>
    <ol className="install-steps">{guide.steps.map(step=><li key={step}>{step}</li>)}</ol>
    <p className="hint">{guide.note}</p>
    <label className="field">Enlace de ZCalc
      <input readOnly value={url} onFocus={e=>e.currentTarget.select()} />
    </label>
    <button onClick={()=>{
      if(!navigator.clipboard?.writeText) {setMessage('Seleccioná el enlace de arriba y copialo.');return;}
      void navigator.clipboard.writeText(url).then(()=>setMessage('Enlace copiado.'),()=>setMessage('Seleccioná el enlace de arriba y copialo.'));
    }}>Copiar enlace</button>
    <p className="hint" role="status">{message}</p>
    {guide.links?.map(link=><p key={link.href}><a href={link.href} target="_blank" rel="noopener noreferrer">{link.label} ↗</a></p>)}
    <p className="hint">Los documentos siguen guardándose en el navegador y perfil donde trabajás: abrir otro navegador no los traslada. Guardá tus archivos antes de cambiar. Sin conexión funciona después de la primera carga completa; instalar no reemplaza una copia de seguridad de tus archivos.</p>
  </Modal>;
}
