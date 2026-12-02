import {useEffect,useRef,useState} from 'react';
import {useRegisterSW} from 'virtual:pwa-register/react';

/** Activación automática del SW; cada ventana decide cuándo es seguro recargar su propia página. */
export function useAutomaticUpdates(canRestart:boolean) {
  const [ready,setReady]=useState(false);
  const [registration,setRegistration]=useState<ServiceWorkerRegistration>();
  const [restarting,setRestarting]=useState(false);
  const safe=useRef(canRestart);
  safe.current=canRestart;
  useRegisterSW({
    onNeedReload:()=>setReady(true),
    onRegisteredSW:(_url,reg)=>setRegistration(reg),
  });
  useEffect(()=>{
    if(!registration) return;
    let checking=false;
    const check=()=>{
      if(checking || !navigator.onLine || document.visibilityState==='hidden') return;
      checking=true;
      void registration.update().catch(()=>{/* Sin conexión o servidor temporalmente no disponible. */})
        .finally(()=>{checking=false;});
    };
    const interval=window.setInterval(check,15*60*1000);
    window.addEventListener('online',check);
    window.addEventListener('focus',check);
    document.addEventListener('visibilitychange',check);
    return ()=>{
      window.clearInterval(interval);
      window.removeEventListener('online',check);
      window.removeEventListener('focus',check);
      document.removeEventListener('visibilitychange',check);
    };
  },[registration]);
  useEffect(()=>{
    if(!ready || !canRestart) return;
    const timer=window.setTimeout(()=>{
      if(!safe.current) return;
      setRestarting(true);
      window.location.reload();
    },750);
    return ()=>window.clearTimeout(timer);
  },[ready,canRestart]);
  return {updateReady:ready,restarting};
}
