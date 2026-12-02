/* Debe ejecutarse antes del bundle, las fuentes y React.
 * Chrome puede emitir beforeinstallprompt mientras esos recursos aún están cargando. */
(() => {
  const state = { prompt: null, installed: false };
  window.__zcalcInstallState = state;
  window.addEventListener('beforeinstallprompt', event => {
    event.preventDefault();
    state.prompt = event;
    state.installed = false;
  });
  window.addEventListener('appinstalled', () => {
    state.prompt = null;
    state.installed = true;
  });
})();
