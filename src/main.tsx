import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import App from './App';
import './styles.css';
import { loadFonts } from './ui/fonts';

async function start() {
  const root=document.getElementById('root')!;
  root.textContent='Cargando ZCalc…';
  // Antes de registrar el SW: mantener en memoria los exportadores de esta versión.
  // Una ventana con cambios puede seguir abierta después de activar una actualización;
  // el servidor/caché ya no tienen por qué conservar los chunks de la versión anterior.
  const results=await Promise.allSettled([loadFonts(),import('./io/xlsx'),import('./io/sheetjs')]);
  results.forEach(result=>{
    if(result.status==='rejected') console.error('No se pudo cargar un recurso de ZCalc.',result.reason);
  });
  createRoot(root).render(<StrictMode><App /></StrictMode>);
}
void start();
