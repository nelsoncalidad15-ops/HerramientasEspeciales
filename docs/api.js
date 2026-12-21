/* Adaptador HTTP. La clave se conserva sólo en memoria, nunca en el repositorio. */
(() => {
  let accessKey = '';
  const readActions = new Set(['getWorkspaceV2','getAppData','listarOperacionesHerramienta','historialKitV4']);
  async function request(action, args, key = accessKey) {
    if (!key) throw new Error('Ingresá la clave en Conectar para cargar los datos de la planilla.');
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 90000);
    let response;
    try {
      response = await fetch(window.AUTOSOL_CONFIG.apiUrl, {
        method:'POST', redirect:'follow', credentials:'omit',
        headers:{'Content-Type':'text/plain;charset=utf-8'},
        body:JSON.stringify({action,args,key}), signal:controller.signal
      });
      const result = await response.json();
      if (!response.ok || typeof result.ok !== 'boolean') throw new Error('Respuesta no válida del servidor.');
      if (!result.ok) throw Object.assign(new Error(result.error || 'No se pudo completar la operación.'), {apiError:true});
      return result.data;
    } catch (error) {
      if (error.apiError) throw error;
      throw new Error(readActions.has(action)
        ? 'No se pudo leer Apps Script. Verificá que esté instalada la API y publicada para acceso externo.'
        : 'No se pudo confirmar el guardado. Actualizá y revisá la planilla antes de repetir: el servidor podría haber aplicado el cambio.');
    } finally { clearTimeout(timer); }
  }
  function runner(success = () => {}, failure = e => window.toast(e.message)) {
    return new Proxy({}, {get(_, action) {
      if (action === 'withSuccessHandler') return fn => runner(fn, failure);
      if (action === 'withFailureHandler') return fn => runner(success, fn);
      return (...args) => { request(action,args).then(success,failure); };
    }});
  }
  window.autosol = {run:runner()};
  window.addEventListener('DOMContentLoaded', () => {
    const form = document.getElementById('connectionForm');
    form.addEventListener('submit', async event => {
      event.preventDefault();
      const input = document.getElementById('accessKey');
      const button = document.getElementById('connectButton');
      const status = document.getElementById('connectionStatus');
      button.disabled = true;
      status.textContent = 'Conectando…';
      try {
        const data = await request('getWorkspaceV2', [], input.value.trim());
        if (!data || !Array.isArray(data.inventory)) throw new Error('La API no devolvió el inventario.');
        accessKey = input.value.trim();
        input.value = '';
        status.textContent = 'Conectado a ' + data.sucursal + '. Los cambios se guardan en la planilla.';
        window.refresh();
      } catch (error) { status.textContent = error.message; }
      finally { button.disabled = false; }
    });
  });
})();
