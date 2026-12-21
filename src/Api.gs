/** API para la web externa. No sirve archivos HTML. */
function apiJson_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return apiJson_({ok:true, service:'Autosol API', version:1});
}
function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents;
    if (!body || body.length > 25000000) throw Error('Solicitud vacía o demasiado grande.');
    const request = JSON.parse(body);
    const key = PropertiesService.getScriptProperties().getProperty('API_ACCESS_KEY');
    if (!key || key.length < 24 || typeof request.key !== 'string' || request.key !== key) {
      return apiJson_({ok:false, code:'AUTH', error:'Clave de acceso incorrecta o sin configurar.'});
    }
    const actions = {
      getWorkspaceV2, getAppData, listarOperacionesHerramienta, historialKitV4,
      registrarHerramienta, actualizarDatosHerramienta, registrarCalibracion,
      subirCertificado, crearEnvio, actualizarEnvio, revertirOperacionHerramienta,
      revertirCampaniaCompleta, quitarHerramientaDeCampania,
      guardarDisponibilidadV4, guardarRequisitoV4, registrarLecturaHorasV4,
      enviarAlertasManuales
    };
    if (!Object.prototype.hasOwnProperty.call(actions, request.action)) throw Error('Acción no permitida.');
    if (!Array.isArray(request.args) || request.args.length > 1) throw Error('Argumentos incorrectos.');
    return apiJson_({ok:true, data:actions[request.action].apply(null, request.args)});
  } catch (error) {
    return apiJson_({ok:false, code:'REQUEST', error:String(error.message || error)});
  }
}

/** Ejecutar manualmente una vez. Nunca sobrescribe un inventario existente. */
function inicializarBaseSalta() {
  if (sucursalKitV4_() !== 'Salta') throw Error('La base de 61 herramientas corresponde a Salta.');
  inicializarV4();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = getSpreadsheet_().getSheetByName(CFG.SHEETS.inventario);
    validarEstructuraInventario_(sh);
    if (sh.getLastRow() > 1) throw Error('El inventario ya contiene datos. No se importó ni reemplazó ninguna herramienta.');
    const rows = Utilities.parseCsv(BASE_SALTA_TSV_, '\t').slice(1).filter(r=>r.some(Boolean));
    if (rows.length !== 61 || rows.some(r=>r.length !== 32)) throw Error('Base inicial inválida.');
    sh.getRange(2,1,rows.length,32).setNumberFormat('@').setValues(rows.map(r=>r.map(kitSafeV4_)));
    SpreadsheetApp.flush();
    return 'Base Salta cargada: 61 herramientas. Catálogo inicializado. Los historiales y certificados anteriores deben copiarse desde sus fuentes originales.';
  } finally { lock.releaseLock(); }
}
