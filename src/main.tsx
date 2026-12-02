import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import App from './App';
import './styles.css';
import { loadFonts } from './ui/fonts';

async function start() {
  const root=document.getElementById('root')!;
  root.textContent='Cargando ZCalc…';
  try { await loadFonts(); } catch(error) {
    // Ante una descarga fallida se permite recuperar documentos con fuentes del sistema.
    console.error('No se pudieron cargar las fuentes de ZCalc.',error);
  }
  createRoot(root).render(<StrictMode><App /></StrictMode>);
}
void start();
