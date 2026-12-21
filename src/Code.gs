/***** AUTOSOL - Gestión de Herramientas y Calibraciones *****/
const CFG = { 
  TZ: 'America/Argentina/Cordoba', 
  SHEETS: { 
    inventario: 'Herramientas Especiales', 
    historial: 'Historial de Calibraciones', 
    envios: 'Envíos', 
    detalle: 'Detalle de Envíos', 
    certificados: 'Certificados', 
    horas: 'Control de Horas', 
    intervalos: 'Historial de Intervalos', 
    config: 'Configuración', 
    alertas: 'Registro de Alertas',
    auditoria: 'Auditoría de Cambios' 
  }, 
  HORAS_CODIGO: 'CO-01', 
  get EMAIL_ALERTAS(){return PropertiesService.getScriptProperties().getProperty('EMAIL_ALERTAS')||'';},
  get EMAIL_CC(){return PropertiesService.getScriptProperties().getProperty('EMAIL_CC')||'';},
  get CARPETA_DRIVE_ID(){return carpetaPruebaV4_();},
  get URL_PLANILLA(){return 'https://docs.google.com/spreadsheets/d/'+configSheetV4_()+'/edit';},
  get URL_APP_WEB(){return PropertiesService.getScriptProperties().getProperty('APP_URL')||'';}
};

const HEADERS = {
  inventario: [
    'N.º', 'Código / N.º de Serie', 'Instrumento de Prueba', 'Marca', 'Rango', 
    'Modelo / Serie', 'Medición', 'Tolerancias', 'Tipo de Control', 'Intervalo de Calibración', 
    'Unidad del Intervalo', 'Verificación a través de', 'Grupo de Envío', 'Locación', 
    'Kit Experto', 'Trazabilidad (N-5)', 'Trazabilidad (N-4)', 'Trazabilidad (N-3)', 'Trazabilidad (N-2)', 'Trazabilidad (N-1)', 'Última Calibración', 'Vencimiento Técnico', 'Fecha de Envío al LAB', 
    'Fecha Límite de Envío', 'Fecha Programada de Envío', 'Fecha Real de Envío', 
    'Estado de Calibración', 'Estado del Proceso', 'Último Certificado', 
    'Enlace al Certificado', 'Activa', 'Observaciones'
  ],
  historial: ['Código / N° Serie', 'Instrumento de Prueba', 'Marca', 'Rango', 'Modelo / Serie', 'Medición', 'Tolerancias', 'Tipo de control', 'Intervalo de medición (meses)', 'Verificación a través de', 'Referencia de trazabilidad', 'Fecha de calibración', 'Certificado de la calibración'],
  envios: ['ID Envío', 'Nombre de Campaña', 'Año', 'Grupo de Envío', 'Tipo de Verificación', 'Fecha Programada', 'Fecha Real de Envío', 'Laboratorio / Entidad', 'Responsable', 'Estado del Envío', 'Fecha de Recepción', 'Observaciones'],
  detalle: ['ID Detalle', 'ID Envío', 'Código', 'Instrumento', 'Vencimiento Técnico', 'Fecha Límite de Envío', 'Fecha de Envío', 'Fecha de Recepción', 'Estado Individual', 'Observaciones'],
  certificados: ['ID Certificado', 'Código', 'Instrumento', 'ID Envío', 'N.º de Certificado', 'Fecha de Calibración', 'Fecha de Emisión', 'Fecha de Vencimiento', 'Laboratorio / Entidad', 'Resultado', 'Archivo PDF', 'Enlace al PDF', 'Fecha de Carga', 'Usuario que Cargó'],
  horas: ['Código', 'Fecha de Lectura', 'Horómetro Actual', 'Horómetro de Última Intervención', 'Horas Transcurridas', 'Horas Restantes', 'Intervalo de Horas', 'Estado', 'Responsable', 'Observaciones'],
  intervalos: ['ID Cambio', 'Código', 'Intervalo Anterior', 'Unidad Anterior', 'Nuevo Intervalo', 'Nueva Unidad', 'Circular / Documento de Referencia', 'Fecha de Modificación', 'Usuario que Modificó', 'Motivo del Cambio', 'Instrumento', 'Activo Anterior', 'Activo Nuevo', 'Verificación Anterior', 'Verificación Nueva', 'Grupo Anterior', 'Grupo Nuevo', 'Vencimiento Anterior', 'Vencimiento Nuevo', 'Tipo Control Anterior', 'Tipo Control Nuevo', 'Kit Experto Anterior', 'Kit Experto Nuevo'],
  config: ['Parámetro', 'Valor', 'Observación'],
  auditoria: ['ID Operación','Fecha','Usuario','Acción','Código','Instrumento','ID Envío','Descripción','Estado','Fecha Reversión','Usuario Reversión','Motivo Reversión','Instantánea Anterior','Instantánea Posterior'],
  alertas: ['ID Alerta', 'Código', 'Instrumento', 'Tipo de Alerta', 'Fecha de Envío', 'Destinatario', 'ID Envío', 'Estado del Correo', 'Observaciones']
};

function doGet() { 
  return HtmlService.createHtmlOutputFromFile('Index') 
    .setTitle('Autosol | Gestión de calibraciones') 
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); 
}

function onOpen(e) { 
  // Nunca modificar la vinculación de prueba automáticamente.
  SpreadsheetApp.getUi() 
    .createMenu('🧰 Herramientas Especiales') 
    .addItem('Preparar / verificar hojas', 'ejecutarPreparacionDesdeMenu') 
    .addItem('Abrir aplicación web', 'mostrarAccesoApp') 
    .addSeparator() 
    .addItem('Instalar alertas automáticas', 'ejecutarInstalacionAlertasDesdeMenu') 
    .addSeparator()
    .addItem('Diagnóstico de alertas (sin envíos)', 'diagnosticarAlertasAutosol')
    .addItem('Enviar prueba solo a mi correo', 'enviarPruebaReporteAutosol')
    .addItem('Recuperar reporte mensual', 'recuperarReporteMensual')
    .addToUi(); 
}

function configSheetV4_(){
  const p=PropertiesService.getScriptProperties(),id=p.getProperty('AUTOSOL_SPREADSHEET_ID');
  if(p.getProperty('MODE')!=='PRUEBA'||!id)throw Error('Configurá MODE=PRUEBA y AUTOSOL_SPREADSHEET_ID.');
  if(id==='1_J-51bn06L8tkJEoR4IBMWTka6-7HtTB5Sm5XmiusNM')throw Error('No se permite la planilla productiva de Salta desde este piloto.');
  return id;
}
function carpetaPruebaV4_(){
  configSheetV4_();
  const id=PropertiesService.getScriptProperties().getProperty('DRIVE_FOLDER_ID');
  if(!id||id==='1KsezSGvIJ6Dd7YV9_PVi-5wPujMVbCGA')throw Error('Configurá una carpeta NUEVA de Drive de prueba.');
  return id;
}
function getSpreadsheet_(){return SpreadsheetApp.openById(configSheetV4_());}
function habilitarAlertasV4_(){
  configSheetV4_();
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('ALERTS_ENABLED')!=='SI'||!CFG.EMAIL_ALERTAS)throw Error('Alertas desactivadas en la prueba. Configurar destinatarios de prueba y ALERTS_ENABLED=SI explícitamente.');
}
function enviarCorreoV4_(to,subject,body,options){habilitarAlertasV4_();return GmailApp.sendEmail(to,subject,body,options);}

function ejecutarPreparacionDesdeMenu() { const mensaje = prepararAplicacion(); SpreadsheetApp.getUi().alert(mensaje); }

function ejecutarInstalacionAlertasDesdeMenu() {
  const ui = SpreadsheetApp.getUi();

  try {
    const resultado = instalarAlertasAutomaticas();

    ui.alert(
      'Alertas automáticas',
      resultado,
      ui.ButtonSet.OK
    );

  } catch (error) {
    console.error(error.stack || error);

    ui.alert(
      'Error al instalar las alertas',
      String(error.message || error) +
      '\n\nAbrí Apps Script → Ejecuciones para ver el detalle.',
      ui.ButtonSet.OK
    );
  }
}


function mostrarAccesoApp() { 
  const configurada = CFG.URL_APP_WEB && CFG.URL_APP_WEB !== 'PEGAR_AQUI_TU_LINK_DE_LA_APP_WEB' ? CFG.URL_APP_WEB : ''; 
  const url = configurada || ScriptApp.getService().getUrl();
  if (!url) { 
    SpreadsheetApp.getUi().alert('La aplicación todavía no tiene una implementación web disponible.'); 
    return; 
  }
  const html = HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;padding:18px;color:#0f172a"><p>Aplicación disponible:</p><p><a href="' + url + '" target="_blank" style="padding:10px 16px;background:#2563eb;color:white;border-radius:7px;text-decoration:none;font-weight:bold">Abrir aplicación</a></p></div>').setWidth(340).setHeight(170);
  SpreadsheetApp.getUi().showModalDialog(html, 'Autosol | Herramientas Especiales'); 
}

function prepararAplicacion() { 
  const ss = getSpreadsheet_(); 
  Object.keys(HEADERS).forEach(k => { 
    const name = CFG.SHEETS[k]; 
    let sh = ss.getSheetByName(name); 
    if (!sh) sh = ss.insertSheet(name); 
    const headers = HEADERS[k]; 
    if (sh.getLastRow() === 0) { 
      sh.getRange(1, 1, 1, headers.length).setValues([headers]); 
    } else { 
      ensureHeaders_(sh, headers);
    } 
    sh.setFrozenRows(1); 
  }); 
  return 'Preparación completada correctamente.'; 
}

function canonicalHeader_(value) {
  const n = norm_(value);
  // El nombre histórico de esta columna tiene dos variantes equivalentes.
  const aliases = ['Código / N.º de Serie', 'Código / N° Serie', 'Código / Nº Serie'];
  return aliases.some(x => norm_(x) === n) ? 'codigo de serie (equivalente)' : n;
}

/**
 * Inventario maestro: estructura fija de 32 columnas (A:AF).
 * Valida sin agregar columnas. Las eventuales columnas sobrantes no se usan.
 */
function validarEstructuraInventario_(sh) {
  if (!sh) throw new Error('No se encontró la hoja "' + CFG.SHEETS.inventario + '".');
  if (sh.getLastRow() < 1 || sh.getLastColumn() < HEADERS.inventario.length) {
    throw new Error('El inventario debe tener sus 32 encabezados, desde A1 hasta AF1. No se modificó ninguna columna.');
  }
  const actuales = sh.getRange(1, 1, 1, HEADERS.inventario.length).getDisplayValues()[0];
  HEADERS.inventario.forEach((esperado, i) => {
    if (norm_(actuales[i]) !== norm_(esperado)) {
      throw new Error('Encabezado incorrecto en la columna ' + columnaALetra_(i + 1) +
        ': se esperaba "' + esperado + '" y se encontró "' + (actuales[i] || '(vacío)') +
        '". No se creó ni modificó ninguna columna.');
    }
  });
  return true;
}

/** Prepara otras hojas; jamás añade encabezados al inventario ya existente. */
function ensureHeaders_(sh, requiredHeaders) {
  if (!sh) throw new Error('No se encontró una hoja requerida.');
  if (sh.getName() === CFG.SHEETS.inventario) {
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS.inventario.length).setValues([HEADERS.inventario]);
      return;
    }
    validarEstructuraInventario_(sh);
    return;
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    return;
  }
  const current = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0] || [];
  const existing = new Set(current.map(canonicalHeader_));
  requiredHeaders.forEach(h => {
    const canonical = canonicalHeader_(h);
    if (!existing.has(canonical)) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
      existing.add(canonical);
    }
  });
}

function columnaALetra_(n) {
  let s = '';
  while (n > 0) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); }
  return s;
}

/**
 * Sincroniza las dos columnas de estado sin reescribir otras columnas ni formulas.
 * Vencimiento: Vencido / Por vencer (en un mes calendario) / Vigente.
 * Proceso: En proceso solo con envio real sin recepcion; Finalizado si vigente;
 * No iniciado si vencido y sin envio abierto.
 */
function actualizarEstadosInventario_(sh) {
  if (!sh || sh.getLastRow() < 2) return;
  validarEstructuraInventario_(sh);
  const ss = getSpreadsheet_();
  const det = ss.getSheetByName(CFG.SHEETS.detalle);
  const pendientes = new Set();
  if (det && det.getLastRow() > 1) {
    const dh = headerMap_(det);
    const rows = det.getRange(2, 1, det.getLastRow()-1, det.getLastColumn()).getValues();
    rows.forEach(r => {
      const code = identidadHerramienta_(getCell_(r,dh,['Código']),getCell_(r,dh,['Instrumento']));
      const enviado = parseDate_(getCell_(r,dh,['Fecha de Envío']));
      const recibido = parseDate_(getCell_(r,dh,['Fecha de Recepción']));
      if (code && enviado && !recibido) pendientes.add(code);
    });
  }
  const h = headerMap_(sh), last = sh.getLastRow();
  const rows = sh.getRange(2,1,last-1,HEADERS.inventario.length).getValues();
  const hoy = startDay_(new Date()), umbral = addMonths_(hoy, 1);
  rows.forEach((r,i)=>{
    const code = identidadHerramienta_(getCell_(r,h,['Código / N.º de Serie']),getCell_(r,h,['Instrumento de Prueba']));
    if (!code) return;
    const fecha = parseDate_(getCell_(r,h,['Vencimiento Técnico']));
    const estadoCal = !fecha ? '' : fecha < hoy ? 'Vencido' : fecha <= umbral ? 'Por vencer' : 'Vigente';
    // Se considera vigente también la herramienta por vencer, hasta el día de expiración.
    const estadoProceso = pendientes.has(code) ? 'En proceso' : fecha && fecha >= hoy ? 'Finalizado' : 'No iniciado';
    if(String(getCell_(r,h,['Estado de Calibración'])||'')!==estadoCal)
      setCellInSheet_(sh,i+2,h,['Estado de Calibración'],estadoCal);
    if(String(getCell_(r,h,['Estado del Proceso'])||'')!==estadoProceso)
      setCellInSheet_(sh,i+2,h,['Estado del Proceso'],estadoProceso);
  });
}


/** Edición controlada sin afectar las cinco columnas de trazabilidad ni los certificados. */
function _actualizarDatosHerramientaCore_(data) {
  validate_(data, ['codigo', 'instrumento', 'activa', 'verificacion']);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const sh = ss.getSheetByName(CFG.SHEETS.inventario);
    validarEstructuraInventario_(sh);
    const fila = buscarHerramientaUnica_(sh, data.codigo, data.instrumento);
    const h = headerMap_(sh);
    const activo = String(data.activa).trim().toUpperCase();
    const permitidos = ['SI', 'NO', 'SUSPENDIDA'];
    if (!permitidos.includes(activo)) throw new Error('Estado activo inválido.');
    const grupo = String(data.grupo || '').trim().toUpperCase();
    if (grupo && !['A','B','C','D','E'].includes(grupo)) throw new Error('Grupo inválido.');
    const verificacion = String(data.verificacion).trim();
    if (!['Ente autorizado', 'Concesionario', 'INTI', 'KAESER'].includes(verificacion))
      throw new Error('Verificación inválida.');
    const tipoControl = String(data.tipoControl ?? '').trim();
    const kitExperto = String(data.kitExperto ?? '').trim();
    if (!tipoControl) throw new Error('Completá el tipo de control.');
    if (tipoControl.length > 180 || kitExperto.length > 180) throw new Error('Tipo de control o Kit Experto demasiado largo.');
    const unidad = String(data.unidad || 'Meses').trim();
    if (!['Meses','Horas'].includes(unidad)) throw new Error('Unidad de intervalo inválida.');
    const intervalo = Number(data.intervalo);
    const maxIntervalo = unidad === 'Horas' ? 100000 : 240;
    if (!Number.isInteger(intervalo) || intervalo < 1 || intervalo > maxIntervalo) {
      throw new Error('Ingresá un intervalo válido en ' + unidad.toLowerCase() + '.');
    }
    const circular = String(data.circular || '').trim();
    const motivo = String(data.motivo || '').trim();
    if (!circular && !motivo) throw new Error('Indicá la circular o el motivo que justifica el cambio.');

    const antes = {
      activa: String(getCellFromSheet_(sh,fila,h,['Activa']) || ''),
      verificacion: String(getCellFromSheet_(sh,fila,h,['Verificación a través de']) || ''),
      grupo: String(getCellFromSheet_(sh,fila,h,['Grupo de Envío']) || ''),
      tipoControl: String(getCellFromSheet_(sh,fila,h,['Tipo de Control']) || ''),
      kitExperto: String(getCellFromSheet_(sh,fila,h,['Kit Experto']) || ''),
      intervalo: Number(getCellFromSheet_(sh,fila,h,['Intervalo de Calibración'])) || 0,
      unidad: String(getCellFromSheet_(sh,fila,h,['Unidad del Intervalo']) || 'Meses'),
      vencimiento: getCellFromSheet_(sh,fila,h,['Vencimiento Técnico']),
      ultima: getCellFromSheet_(sh,fila,h,['Última Calibración'])
    };
    const cambio = norm_(antes.activa)!==norm_(activo) || norm_(antes.verificacion)!==norm_(verificacion) ||
      norm_(antes.grupo)!==norm_(grupo) || antes.intervalo!==intervalo || norm_(antes.unidad)!==norm_(unidad) ||
      norm_(antes.tipoControl)!==norm_(tipoControl) || norm_(antes.kitExperto)!==norm_(kitExperto);
    if (!cambio) return 'No hay cambios para guardar.';

    // Registrar la modificación en una hoja auxiliar; no tocar historia ni trazabilidad.
    const hist = ss.getSheetByName(CFG.SHEETS.intervalos);
    if (!hist) throw new Error('Falta la hoja Historial de Intervalos. Ejecutá Preparar / verificar hojas.');
    ensureHeaders_(hist, HEADERS.intervalos);
    const hh = headerMap_(hist);
    let vencimientoNuevo = antes.vencimiento;
    const cal = parseDate_(antes.ultima);
    if ((antes.intervalo !== intervalo || norm_(antes.unidad)!==norm_(unidad)) && cal && unidad === 'Meses') vencimientoNuevo = addMonths_(cal,intervalo);
    const reg = new Array(hist.getLastColumn()).fill('');
    const vals = {
      'ID Cambio':'CAM-'+Utilities.getUuid().slice(0,8).toUpperCase(),
      'Código':data.codigo, 'Instrumento':data.instrumento,
      'Intervalo Anterior':antes.intervalo, 'Unidad Anterior':antes.unidad,
      'Nuevo Intervalo':intervalo, 'Nueva Unidad':unidad,
      'Circular / Documento de Referencia':circular,
      'Fecha de Modificación':new Date(),
      'Usuario que Modificó':Session.getActiveUser().getEmail() || 'No disponible',
      'Motivo del Cambio':motivo,
      'Activo Anterior':antes.activa,'Activo Nuevo':activo,
      'Verificación Anterior':antes.verificacion,'Verificación Nueva':verificacion,
      'Grupo Anterior':antes.grupo,'Grupo Nuevo':grupo,
      'Tipo Control Anterior':antes.tipoControl,'Tipo Control Nuevo':tipoControl,
      'Kit Experto Anterior':antes.kitExperto,'Kit Experto Nuevo':kitExperto,
      'Vencimiento Anterior':antes.vencimiento,'Vencimiento Nuevo':vencimientoNuevo
    };
    Object.keys(vals).forEach(k=>put_(reg,hh,[k],vals[k]));
    hist.appendRow(reg);

    setCellInSheet_(sh,fila,h,['Activa'],activo);
    setCellInSheet_(sh,fila,h,['Verificación a través de'],verificacion);
    setCellInSheet_(sh,fila,h,['Grupo de Envío'],grupo);
    setCellInSheet_(sh,fila,h,['Tipo de Control'],tipoControl);
    setCellInSheet_(sh,fila,h,['Kit Experto'],kitExperto);
    if (antes.intervalo !== intervalo || norm_(antes.unidad)!==norm_(unidad)) {
      setCellInSheet_(sh,fila,h,['Intervalo de Calibración'],intervalo);
      setCellInSheet_(sh,fila,h,['Unidad del Intervalo'],unidad);
      // Si el control es por horas no se deduce vencimiento de una fecha.
      if (cal && unidad === 'Meses') {
        setCellInSheet_(sh,fila,h,['Vencimiento Técnico'],vencimientoNuevo);
        setCellInSheet_(sh,fila,h,['Fecha de Envío al LAB'],addMonths_(vencimientoNuevo,-1));
        setCellInSheet_(sh,fila,h,['Fecha Límite de Envío'],addDays_(addMonths_(vencimientoNuevo,1),-1));
      }
    }
    actualizarEstadosInventario_(sh);
    return 'Herramienta actualizada. Cambio documentado en Historial de Intervalos.';
  } finally { lock.releaseLock(); }
}

function getAppData() { 
  const ss = getSpreadsheet_(); 
  const shInv = ss.getSheetByName(CFG.SHEETS.inventario);
  
  // Mantiene los estados reales sincronizados también cuando la fecha vence por el paso de los días.
  actualizarEstadosInventario_(shInv);

  if (!shInv) throw new Error('No existe la hoja de inventario: ' + CFG.SHEETS.inventario);
  validarEstructuraInventario_(shInv);
  const inv = readObjects_(shInv); 
  const hist = readObjects_(ss.getSheetByName(CFG.SHEETS.historial)); 
  const env = readObjects_(ss.getSheetByName(CFG.SHEETS.envios)); 
  const det = readObjects_(ss.getSheetByName(CFG.SHEETS.detalle)); 
  const cert = readObjects_(ss.getSheetByName(CFG.SHEETS.certificados)); 
  const alerts = readObjects_(ss.getSheetByName(CFG.SHEETS.alertas));
  const hours = readObjects_(ss.getSheetByName(CFG.SHEETS.horas));
  
  const inventory = inv.map(o => {
    const x = lowerMap_(o);
    return {
      numero: val_(x, ['n.º', 'nº', 'n°', 'n.o', 'no.', 'nro', 'numero']),
      codigo: val_(x,['codigo / n° serie','código / n° serie','codigo / n.º de serie','código / n.º de serie','codigo / nº serie','código / nº serie','codigo','código']),
      instrumento: val_(x,['instrumento de prueba','instrumento']),
      marca: val_(x,['marca']), 
      rango: val_(x,['rango']),
      modelo: val_(x,['modelo / serie','modelo/serie']),
      medicion: val_(x,['medicion','medición']),
      tolerancias: val_(x,['tolerancias']),
      grupo: val_(x,['grupo de envio','grupo de envío']),
      control: val_(x,['tipo de control']),
      verificacion: val_(x,['verificacion a traves de','verificación a través de']),
      intervalo: val_(x,['intervalo de calibracion','intervalo de calibración','intervalo de medicion (meses)','intervalo de medición (meses)']),
      unidad: val_(x,['unidad del intervalo']),
      locacion: val_(x,['locacion','locación','ubicacion','ubicación']),
      kitExperto: val_(x,['kit experto','kit']),
      ultima: dateOut_(val_(x,['ultima calibracion','última calibración'])),
      vencimiento: dateOut_(val_(x,['vencimiento tecnico','vencimiento técnico'])),
      envioLab: dateOut_(val_(x,['fecha de envio al lab','fecha de envío al lab'])),
      limite: dateOut_(val_(x,['fecha limite de envio','fecha límite de envío'])),
      estadoCal: val_(x,['estado de calibracion','estado de calibración']),
      estadoProceso: val_(x,['estado del proceso']),
      activa: val_(x,['activa']),
      observaciones: val_(x,['observaciones']),
      raw: o
    };
  }).filter(x => x.codigo || x.instrumento);

  const counts = { total: inventory.filter(t => !isInactive_(t.activa)).length, disponibles: 0, enCalibracion: 0, proximas: 0, vencidas: 0, sinControl: 0 };
  const today = startDay_(new Date());

  inventory.forEach(t => {
    if (isInactive_(t.activa)) return;
    const grupo = String(t.grupo || '').trim().toUpperCase();
    if (!grupo || grupo === 'E') { counts.sinControl++; return; }

    // Un instrumento que ya está en proceso no debe aparecer como disponible.
    const estado = norm_(t.estadoProceso);
    if (estado === 'en proceso') {
      counts.enCalibracion++;
      return;
    }
    const fecha = parseDate_(t.vencimiento);
    if (!fecha) { counts.sinControl++; return; }
    if (fecha < today) counts.vencidas++;
    else if (fecha <= addMonths_(today, 1)) counts.proximas++;
    else counts.disponibles++;
  });

  return sanitizeDates_({
    inventory, history: hist, shipments: env, details: det, certificates: cert,
    hours, alerts, counts, groups: ['A', 'B', 'C', 'D', 'E']
  });
}

function getNextNumero_(sh) {
  if (!sh || sh.getLastRow() < 2) return 91;
  const map = headerMap_(sh);
  const candidateList = ['N.º', 'Nº', 'N°', 'N.o', 'No.', 'Nro', 'Número', 'Numero'];
  const colIdx = findHeaderIndex_(map, candidateList);
  
  let maxNum = 90;
  
  if (colIdx !== -1) {
    const lastRow = sh.getLastRow();
    const colData = sh.getRange(2, colIdx + 1, lastRow - 1, 1).getValues();
    colData.forEach(r => {
      const parsed = parseInt(String(r[0] || '').replace(/\D/g, ''), 10);
      if (!isNaN(parsed) && parsed > maxNum) {
        maxNum = parsed;
      }
    });
  }
  return maxNum + 1;
}

function _registrarHerramientaCore_(data) { 
  validate_(data, ['codigo', 'instrumento']); 
  const sh = sheet_(CFG.SHEETS.inventario);
  ensureHeaders_(sh, HEADERS.inventario);
  
  const headers = headerMap_(sh);
  const code = String(data.codigo).trim();
  
  const duplicate = readObjects_(sh).some(o => { 
    const x = lowerMap_(o); 
    const c = val_(x, ['codigo / n.º de serie', 'codigo / n° serie', 'código / n.º de serie', 'codigo']); 
    const inst = val_(x, ['instrumento de prueba', 'instrumento']); 
    const mod = val_(x, ['modelo / serie', 'modelo/serie']); 
    return norm_(c) === norm_(code) && norm_(inst) === norm_(data.instrumento); 
  }); 
  if (duplicate) throw new Error('Ya existe una herramienta con el mismo código e instrumento. Diferenciala en el nombre del instrumento.');

  // Sólo las columnas del esquema A:AF (32 celdas).
  // No depender de columnas adicionales fuera de AF.
  const row = new Array(HEADERS.inventario.length).fill('');

  const siguienteNro = getNextNumero_(sh);
  put_(row, headers, ['N.º', 'Nº', 'N°', 'N.o', 'No.', 'Nro', 'Número', 'Numero'], siguienteNro);
  
  put_(row, headers, ['Código / N.º de Serie', 'Código / N° Serie', 'Código'], code);
  put_(row, headers, ['Instrumento de Prueba'], data.instrumento);
  put_(row, headers, ['Marca'], data.marca || '');
  put_(row, headers, ['Rango'], data.rango || '');
  put_(row, headers, ['Modelo / Serie'], data.modelo || '');
  put_(row, headers, ['Medición'], data.medicion || '');
  put_(row, headers, ['Tolerancias'], data.tolerancias || '');
  put_(row, headers, ['Tipo de Control'], data.tipoControl || 'Calibración');
  put_(row, headers, ['Intervalo de Calibración'], data.intervalo || 12);
  put_(row, headers, ['Unidad del Intervalo'], 'Meses');
  put_(row, headers, ['Verificación a través de'], data.verificacion || (data.grupo === 'E' ? 'Concesionario' : 'Ente autorizado'));
  put_(row, headers, ['Grupo de Envío'], data.grupo || '');
  put_(row, headers, ['Locación'], data.locacion || '');
  put_(row, headers, ['Kit Experto'], data.kitExperto || '');
  put_(row, headers, ['Activa'], 'SI');

  const hoy = startDay_(new Date());
  let expiry = null;
  
  if (data.fechaCalibracion && String(data.fechaCalibracion).trim() !== '') {
    const cal = parseDate_(data.fechaCalibracion);
    if (cal) {
      const months = Number(data.intervalo || 12);
      expiry = months > 0 ? addMonths_(cal, months) : cal;
      put_(row, headers, ['Última Calibración'], cal);
      put_(row, headers, ['Vencimiento Técnico'], expiry);
      put_(row, headers, ['Fecha de Envío al LAB'], addMonths_(expiry, -1));
      put_(row, headers, ['Fecha Límite de Envío'], addDays_(addMonths_(expiry, 1), -1));
    }
  } else {
    put_(row, headers, ['Última Calibración'], '');
    put_(row, headers, ['Vencimiento Técnico'], '');
    put_(row, headers, ['Fecha de Envío al LAB'], '');
    put_(row, headers, ['Fecha Límite de Envío'], '');
  }

  const estadoCalibracion = !expiry ? '' : expiry < hoy ? 'Vencido' : expiry <= addMonths_(hoy,1) ? 'Por vencer' : 'Vigente';
  const estadoProceso = !expiry || expiry < hoy ? 'No iniciado' : 'Finalizado';
  
  put_(row, headers, ['Estado de Calibración'], estadoCalibracion);
  put_(row, headers, ['Estado del Proceso'], estadoProceso);

  sh.appendRow(row);

  if (data.fechaCalibracion && String(data.fechaCalibracion).trim() !== '') {
    const cal = parseDate_(data.fechaCalibracion);
    if (cal) {
      try {
        appendHistory_(data, cal);
      } catch (err) {}
    }
  }
  return 'Herramienta registrada correctamente.';
}

function _crearEnvioCore_(data) {
  if (!data || !Array.isArray(data.items) || !data.items.length) throw new Error('Seleccioná al menos una herramienta.');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_(), sh = ss.getSheetByName(CFG.SHEETS.envios), det = ss.getSheetByName(CFG.SHEETS.detalle), inv = ss.getSheetByName(CFG.SHEETS.inventario);
    ensureHeaders_(sh, HEADERS.envios); ensureHeaders_(det, HEADERS.detalle);
    validarEstructuraInventario_(inv);
    const items = data.items.map(t=>typeof t==='string'?{codigo:t}:t);
    if(items.some(t=>!t.codigo)||new Set(items.map(t=>identidadHerramienta_(t.codigo,t.instrumento))).size!==items.length)
      throw new Error('Herramientas vacías o repetidas en el envío.');
    const im = headerMap_(inv), dm = headerMap_(det), em = headerMap_(sh);
    const selected = items.map(item => {
      const code=String(item.codigo).trim();
      const row=buscarHerramientaUnica_(inv,code,item.instrumento);
      const active = getCellFromSheet_(inv, row, im, ['Activa']);
      if (isInactive_(active)) throw new Error('Herramienta inactiva: ' + code);
      const process = norm_(getCellFromSheet_(inv, row, im, ['Estado del Proceso']));
      if (['en proceso', 'enviado', 'en calibracion', 'en laboratorio'].includes(process)) throw new Error('Ya está en proceso: ' + code + ' / ' + (item.instrumento||''));
      return {code, row, instrumento:getCellFromSheet_(inv,row,im,['Instrumento de Prueba']), grupo:String(getCellFromSheet_(inv,row,im,['Grupo de Envío'])||'Sin grupo'), vencimiento:getCellFromSheet_(inv,row,im,['Vencimiento Técnico']), limite:getCellFromSheet_(inv,row,im,['Fecha Límite de Envío'])};
    });
    const groups = [...new Set(selected.map(x => x.grupo))].sort();
    const id = 'ENV-' + Utilities.getUuid().slice(0,8).toUpperCase();
    const now = new Date();
    const planned = data.fechaProgramada ? parseDate_(data.fechaProgramada) : null;
    const sent = data.fechaReal ? parseDate_(data.fechaReal) : null;
    if (data.fechaProgramada && !planned) throw new Error('Fecha programada inválida.');
    if (data.fechaReal && !sent) throw new Error('Fecha real inválida.');
    const row = new Array(sh.getLastColumn()).fill('');
    const rec = {'ID Envío':id,'Nombre de Campaña':data.campania||('Envío '+Utilities.formatDate(now,CFG.TZ,'yyyy-MM-dd')),'Año':now.getFullYear(),'Grupo de Envío':groups.join(', '),'Tipo de Verificación':selected.every(x=>x.grupo==='E')?'Concesionario':(selected.some(x=>x.grupo==='E')?'Mixto':'Ente autorizado'),'Fecha Programada':planned||'','Fecha Real de Envío':sent||'','Laboratorio / Entidad':data.entidad||'','Responsable':data.responsable||'','Estado del Envío':sent?'Enviado':'Pendiente','Observaciones':data.observaciones||''};
    Object.keys(rec).forEach(k=>put_(row,em,[k],rec[k]));
    sh.appendRow(row);
    const detailRows = selected.map(x=>{
      const r=new Array(det.getLastColumn()).fill('');
      const d={'ID Detalle':'DET-'+Utilities.getUuid().slice(0,8).toUpperCase(),'ID Envío':id,'Código':x.code,'Instrumento':x.instrumento,'Vencimiento Técnico':x.vencimiento||'','Fecha Límite de Envío':x.limite||'','Fecha de Envío':sent||'','Estado Individual':sent?'Enviado':'Pendiente de envío'};
      Object.keys(d).forEach(k=>put_(r,dm,[k],d[k])); return r;
    });
    det.getRange(det.getLastRow()+1,1,detailRows.length,det.getLastColumn()).setValues(detailRows);
    selected.forEach(x=>{
      if(sent) setCellInSheet_(inv,x.row,im,['Estado del Proceso'],'En proceso');
      if(planned) setCellInSheet_(inv,x.row,im,['Fecha Programada de Envío'],planned);
      if(sent) setCellInSheet_(inv,x.row,im,['Fecha Real de Envío'],sent);
    });
    actualizarEstadosInventario_(inv);
    return 'Envío creado: '+id+' ('+selected.length+' herramientas)';
  } finally {lock.releaseLock();}
}

/** Actualiza envio completo y opcionalmente carga certificados de cada herramienta recibida. */
function _actualizarEnvioCore_(data) {
  validate_(data,['idEnvio']);
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss=getSpreadsheet_(), sh=ss.getSheetByName(CFG.SHEETS.envios), det=ss.getSheetByName(CFG.SHEETS.detalle), inv=ss.getSheetByName(CFG.SHEETS.inventario);
    const eh=headerMap_(sh), dh=headerMap_(det), ih=headerMap_(inv);
    const er=findRowBy_(sh,eh,['ID Envío'],data.idEnvio);
    if(!er)throw new Error('No se encontro el envio.');
    const oldSent=parseDate_(getCellFromSheet_(sh,er,eh,['Fecha Real de Envío']));
    const oldReceived=parseDate_(getCellFromSheet_(sh,er,eh,['Fecha de Recepción']));
    const fechaEnvio=data.fechaEnvio?parseDate_(data.fechaEnvio):null;
    const fechaRecepcion=data.fechaRecepcion?parseDate_(data.fechaRecepcion):null;
    if(data.fechaEnvio&&!fechaEnvio || data.fechaRecepcion&&!fechaRecepcion)throw new Error('Fecha invalida.');
    const sent=fechaEnvio||oldSent, received=fechaRecepcion||oldReceived;
    const certificates=Array.isArray(data.certificados)?data.certificados:[];
    if(!fechaEnvio&&!fechaRecepcion&&!certificates.length)throw new Error('Ingresa una fecha de envio, recepcion o certificados.');
    if(received&&!sent)throw new Error('Primero debes indicar la fecha real de envio.');
    if(received>startDay_(new Date()) || sent>startDay_(new Date()))throw new Error('Las fechas reales no pueden estar en el futuro.');
    if(received&&received<sent)throw new Error('La recepcion no puede ser anterior al envio.');
    if(certificates.length&&!received)throw new Error('Registra la fecha de recepcion para adjuntar certificados.');
    const details=det.getLastRow()>1?det.getRange(2,1,det.getLastRow()-1,det.getLastColumn()).getValues():[];
    const members=details.map((r,i)=>({r,row:i+2})).filter(x=>String(getCell_(x.r,dh,['ID Envío']))===String(data.idEnvio));
    if(!members.length)throw new Error('El envio no tiene herramientas asociadas.');
    const memberCodes=new Set(members.map(x=>identidadHerramienta_(getCell_(x.r,dh,['Código']),getCell_(x.r,dh,['Instrumento']))));
    const uploaded=new Set();
    certificates.forEach(c=>{
      const code=identidadHerramienta_(c.codigo,c.instrumento);
      if(!c.instrumento||!memberCodes.has(code))throw new Error('El certificado no corresponde a este envio: '+c.codigo);
      if(uploaded.has(code))throw new Error('Herramienta repetida en los certificados: '+c.codigo);
      uploaded.add(code);
      if(!c.numeroCertificado||!c.fechaCalibracion||!Array.isArray(c.files)||!c.files.length)
        throw new Error('Para '+c.codigo+' completa numero, fecha y archivo(s) del certificado.');
      const cal=parseDate_(c.fechaCalibracion);
      if(!cal||cal>startDay_(new Date()))throw new Error('Fecha de calibracion invalida para '+c.codigo);
      if(cal>received)throw new Error('La fecha de calibracion de '+c.codigo+' no puede superar su recepcion.');
      buscarHerramientaUnica_(inv,c.codigo,c.instrumento);
      c.files.forEach(f=>{
        if(!f.base64||!/.+\.(pdf|jpg|jpeg|png)$/i.test(String(f.fileName||'')))
          throw new Error('Archivo invalido para '+c.codigo+'. Usa PDF, JPG, PNG o WEBP.');
      });
    });
    if(fechaEnvio)setCellInSheet_(sh,er,eh,['Fecha Real de Envío'],fechaEnvio);
    if(fechaRecepcion)setCellInSheet_(sh,er,eh,['Fecha de Recepción'],fechaRecepcion);
    setCellInSheet_(sh,er,eh,['Estado del Envío'],received?'Recibido':sent?'Enviado':'Pendiente');
    members.forEach(({r,row})=>{
      const codigo=getCell_(r,dh,['Código']);
      if(fechaEnvio)setCellInSheet_(det,row,dh,['Fecha de Envío'],fechaEnvio);
      if(fechaRecepcion)setCellInSheet_(det,row,dh,['Fecha de Recepción'],fechaRecepcion);
      setCellInSheet_(det,row,dh,['Estado Individual'],received?'Recibido':sent?'Enviado':'Pendiente de envío');
      const ir=buscarHerramientaUnica_(inv,codigo,getCell_(r,dh,['Instrumento']));
      if(ir&&fechaEnvio)setCellInSheet_(inv,ir,ih,['Fecha Real de Envío'],fechaEnvio);
    });
    // Se guarda la calibracion con la fecha del certificado, no con la fecha de recepcion.
    certificates.forEach(c=>{
      _subirCertificadoCore_({codigo:c.codigo,instrumento:c.instrumento,numeroCertificado:c.numeroCertificado,fechaCalibracion:c.fechaCalibracion,idEnvio:data.idEnvio,entidad:getCellFromSheet_(sh,er,eh,['Laboratorio / Entidad']),files:c.files});
    });
    actualizarEstadosInventario_(inv);
    return 'Envio actualizado. '+certificates.length+' herramienta(s) con certificado registrado.';
  } finally {lock.releaseLock();}
}

function actualizarDetalle(data) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(CFG.SHEETS.detalle);
  const headers = headerMap_(sh);
  const row = findRowBy_(sh, headers, ['ID Detalle'], data.idDetalle);
  if (!row) throw new Error('No se encontró el detalle del envío.');
  
  const vals = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  if (data.fechaEnvio) setCell_(vals, headers, ['Fecha de Envío'], parseDate_(data.fechaEnvio));
  if (data.fechaRecepcion) setCell_(vals, headers, ['Fecha de Recepción'], parseDate_(data.fechaRecepcion));
  if (data.estado) setCell_(vals, headers, ['Estado Individual'], data.estado);
  if (data.observaciones !== undefined) setCell_(vals, headers, ['Observaciones'], data.observaciones);
  sh.getRange(row, 1, 1, vals.length).setValues([vals]);

  const code = getCell_(vals, headers, ['Código']);
  const sentDate = getCell_(vals, headers, ['Fecha de Envío']);
  const receivedDate = getCell_(vals, headers, ['Fecha de Recepción']);
  const isRec = isReceived_(data.estado) || !!receivedDate;

  const inv = ss.getSheetByName(CFG.SHEETS.inventario);
  const ih = headerMap_(inv);
  const ir = buscarHerramientaUnica_(inv, code, getCell_(vals, headers, ['Instrumento']));

  if (ir) {
    if (isRec) {
      // Recepcion por si sola no renueva la calibracion.
    } else if (sentDate || data.estado === 'Enviado') {
      setCellInSheet_(inv, ir, ih, ['Estado del Proceso'], 'En proceso');
    }
  }

  actualizarEstadosInventario_(inv);
  return 'Detalle actualizado.';
}

/**
 * P:T = N-5 ... N-1. Conserva las últimas cinco calibraciones
 * en orden cronológico de registro; la nueva fecha entra en T.
 * No duplica la última fecha si la misma calibración se guarda otra vez
 * (por ejemplo, al registrar y luego adjuntar el certificado).
 * El resto de columnas se busca por encabezado, sin índices desplazados.
 */
function actualizarTrazabilidad_(sh, fila, fechaCalibracion) {
  const nueva = parseDate_(fechaCalibracion);
  if (!nueva) throw new Error('Fecha de calibración inválida.');
  const h = headerMap_(sh);
  const ids = [5,4,3,2,1].map(n => findHeaderIndex_(h,['Trazabilidad (N-'+n+')']));
  if (ids.some(x=>x<0) || ids.some((x,i)=>x!==ids[0]+i))
    throw new Error('Faltan las columnas consecutivas P:T de trazabilidad.');
  const anterior = parseDate_(getCellFromSheet_(sh,fila,h,['Última Calibración']));
  if (!anterior || anterior.getTime()===nueva.getTime()) return false;
  if (nueva.getTime()<anterior.getTime())
    throw new Error('La nueva calibración es anterior a la última. Revisá la fecha o revertí primero la última operación.');
  const rango=sh.getRange(fila,ids[0]+1,1,5);
  const previas=rango.getValues()[0];
  rango.setValues([[previas[1],previas[2],previas[3],previas[4],anterior]]);
  rango.setNumberFormat('dd/MM/yyyy');
  return true;
}

function _registrarCalibracionCore_(data) {
  validate_(data, ['codigo']);
  const fecha = data.fechaCalibracion || data.fecha;
  if (!fecha) throw new Error('Falta completar la fecha de calibración.');
  const calDate = parseDate_(fecha);
  if (!calDate) throw new Error('La fecha de calibración no es válida.');

  const ss = getSpreadsheet_();
  const shInv = ss.getSheetByName(CFG.SHEETS.inventario);
  if (!shInv) throw new Error('No se encontró la hoja de inventario.');
  const hInv = headerMap_(shInv);
  const rInv = buscarHerramientaUnica_(shInv, data.codigo, data.instrumento);
  if (!rInv) throw new Error('No existe la herramienta con código: ' + data.codigo);

  let intervalo = Number(getCellFromSheet_(shInv, rInv, hInv, ['Intervalo de Calibración', 'Intervalo de medición (meses)']));
  const unidad = norm_(getCellFromSheet_(shInv,rInv,hInv,['Unidad del Intervalo']));
  if (unidad !== 'meses' || !Number.isFinite(intervalo) || intervalo <= 0) throw Error('Verificar intervalo en meses. No se puede calcular este equipo por fecha.');
  if (calDate > startDay_(new Date())) throw Error('La fecha de control no puede ser futura.');
  const expiry = addMonths_(calDate, intervalo);
  const hoy = startDay_(new Date());

  // Actualizar la ventana de cinco fechas históricas (P:T).
  actualizarTrazabilidad_(shInv, rInv, calDate);
  setCellInSheet_(shInv, rInv, hInv, ['Última Calibración'], calDate);
  setCellInSheet_(shInv, rInv, hInv, ['Vencimiento Técnico'], expiry);
  setCellInSheet_(shInv, rInv, hInv, ['Fecha de Envío al LAB'], addMonths_(expiry, -1));
  setCellInSheet_(shInv, rInv, hInv, ['Fecha Límite de Envío'], addDays_(addMonths_(expiry, 1), -1));
  // Estado calculado a partir del vencimiento tecnico y de los envios en curso.
  actualizarEstadosInventario_(shInv);

  const raw = readObjects_(shInv).find(o => norm_(val_(lowerMap_(o), ['Código / N.º de Serie', 'Código / N° Serie', 'Código'])) === norm_(data.codigo) && norm_(o['Instrumento de Prueba'])===norm_(getCellFromSheet_(shInv,rInv,hInv,['Instrumento de Prueba']))) || {};
  const t = lowerMap_(raw);
  const histData = {
    codigo: data.codigo,
    instrumento: val_(t, ['Instrumento de Prueba']),
    marca: val_(t, ['Marca']), rango: val_(t, ['Rango']),
    modelo: val_(t, ['Modelo / Serie']), medicion: val_(t, ['Medición']),
    tolerancias: val_(t, ['Tolerancias']), tipoControl: val_(t, ['Tipo de Control']),
    intervalo, verificacion: val_(t, ['Verificación a través de']),
    grupo: val_(t, ['Grupo de Envío'])
  };
  appendHistory_(histData, calDate);
  return 'Calibración registrada correctamente.';
}

function subirCertificadoDirecto(data) {
  // Compatibilidad con llamadas anteriores que envían fileData y fileName.
  if (data.fileData && data.fileName) {
    data = Object.assign({}, data, {
      files: [{ fileName: data.fileName, mimeType: guessContentType_(data.fileName), base64: data.fileData }]
    });
  }
  return subirCertificado(data);
}

function _subirCertificadoCore_(data) {
  validate_(data,['codigo','numeroCertificado','fechaCalibracion']);
  if(!Array.isArray(data.files)||!data.files.length) throw new Error('Falta adjuntar el certificado.');
  const fecha=parseDate_(data.fechaCalibracion);
  if(!fecha)throw new Error('Fecha de calibración inválida.');
  const ss=getSpreadsheet_(), inv=ss.getSheetByName(CFG.SHEETS.inventario), ih=headerMap_(inv);
  const ir=buscarHerramientaUnica_(inv,data.codigo,data.instrumento);
  const unidad=norm_(getCellFromSheet_(inv,ir,ih,['Unidad del Intervalo']));
  const intervaloGuard=Number(getCellFromSheet_(inv,ir,ih,['Intervalo de Calibración']));
  if(unidad!=='meses'||!Number.isFinite(intervaloGuard)||intervaloGuard<=0)throw Error('Confirmar intervalo mensual antes de cargar el certificado.');
  if(fecha>startDay_(new Date()))throw Error('Fecha futura no válida.');
  const instrumento=String(getCellFromSheet_(inv,ir,ih,['Instrumento de Prueba']));
  const clean=x=>String(x||'').replace(/[\\/:*?"<>|\x00-\x1f]/g,'_').replace(/\s+/g,' ').trim().slice(0,130);
  const key=clean(data.codigo+' - '+instrumento);
  const nombre=clean(data.codigo+' - '+instrumento+' - '+dateOut_(fecha)+' - '+data.numeroCertificado)+'.pdf';
  const base=DriveApp.getFolderById(CFG.CARPETA_DRIVE_ID);
  const existing=base.getFoldersByName(key);
  const folder=existing.hasNext()?existing.next():base.createFolder(key);
  const types=data.files.map(f=>String(f.mimeType||guessContentType_(f.fileName)));
  const allImages=types.every(t=>t==='image/jpeg'||t==='image/png');
  const singlePdf=data.files.length===1&&types[0]==='application/pdf';
  if(!allImages&&!singlePdf)throw new Error('Adjuntá fotos JPG/PNG o un PDF único; no mezcles tipos.');
  let archivo;
  if(singlePdf){
    archivo=folder.createFile(Utilities.newBlob(Utilities.base64Decode(data.files[0].base64),MimeType.PDF,nombre));
  }else{
    const doc=DocumentApp.create('TEMP - '+key),id=doc.getId();
    try{
      const body=doc.getBody();body.clear();
      body.setMarginTop(25);body.setMarginBottom(25);body.setMarginLeft(30);body.setMarginRight(30);
      data.files.forEach((f,i)=>{
        if(!f.base64)throw new Error('Foto vacía o ilegible.');
        if(i)body.appendPageBreak();
        const blob=Utilities.newBlob(Utilities.base64Decode(f.base64),types[i],f.fileName||('Foto '+(i+1)));
        const img=body.appendImage(blob),w=img.getWidth(),hh=img.getHeight();
        const factor=Math.min(480/w,680/hh,1);
        img.setWidth(Math.max(1,Math.round(w*factor)));img.setHeight(Math.max(1,Math.round(hh*factor)));
      });
      doc.saveAndClose();
      const pdf=DriveApp.getFileById(id).getAs(MimeType.PDF).setName(nombre);
      archivo=folder.createFile(pdf);
    }finally{DriveApp.getFileById(id).setTrashed(true);}
  }
  // Registrar calibración sólo después de generar el archivo PDF.
  _registrarCalibracionCore_({codigo:data.codigo,instrumento,fechaCalibracion:data.fechaCalibracion});
  let intervalo=Number(getCellFromSheet_(inv,ir,ih,['Intervalo de Calibración']));
  if(!Number.isFinite(intervalo)||intervalo<=0)intervalo=12;
  const vence=addMonths_(fecha,intervalo);
  setCellInSheet_(inv,ir,ih,['Último Certificado'],archivo.getName());
  setCellInSheet_(inv,ir,ih,['Enlace al Certificado'],archivo.getUrl());
  const hist=ss.getSheetByName(CFG.SHEETS.historial);
  const hr=findHistoryRow_(hist,data.codigo,fecha,instrumento);
  if(hr)setCellInSheet_(hist,hr,headerMap_(hist),['Certificado de la calibración'],archivo.getUrl());
  const cs=ss.getSheetByName(CFG.SHEETS.certificados);
  ensureHeaders_(cs,HEADERS.certificados);
  const ch=headerMap_(cs),row=new Array(cs.getLastColumn()).fill('');
  const registro={'ID Certificado':'CERT-'+Utilities.getUuid().slice(0,8).toUpperCase(),'Código':data.codigo,'Instrumento':instrumento,
    'ID Envío':data.idEnvio||'','N.º de Certificado':data.numeroCertificado,'Fecha de Calibración':fecha,
    'Fecha de Emisión':fecha,'Fecha de Vencimiento':vence,'Laboratorio / Entidad':data.entidad||'',
    'Resultado':'Registrado','Archivo PDF':archivo.getName(),'Enlace al PDF':archivo.getUrl(),
    'Fecha de Carga':new Date(),'Usuario que Cargó':Session.getActiveUser().getEmail()||''};
  Object.keys(registro).forEach(k=>put_(row,ch,[k],registro[k]));cs.appendRow(row);
  actualizarEstadosInventario_(inv);
  return 'Certificado guardado para '+data.codigo+' / '+instrumento+': '+archivo.getName();
}

function findHistoryRow_(sh, codigo, fecha, instrumento) {
  if (!sh || sh.getLastRow() < 2) return null;
  const map = headerMap_(sh);
  const codeCols = ['Código / N.º de Serie', 'Código / N° Serie', 'Código / Nº Serie', 'Código']
    .map(k => map[norm_(k)]).filter(idx => idx !== undefined);
  const dateIdx = findHeaderIndex_(map, ['Fecha de calibración', 'Fecha de Calibración']);
  const instIdx=findHeaderIndex_(map,['Instrumento de Prueba','Instrumento']);
  if (!codeCols.length || dateIdx < 0) return null;
  const datos = sh.getDataRange().getValues();
  for (let i = datos.length - 1; i >= 1; i--) {
    if (codeCols.some(idx => norm_(datos[i][idx]) === norm_(codigo)) && (!instrumento || (instIdx>=0&&norm_(datos[i][instIdx])===norm_(instrumento)))) {
      const actual = parseDate_(datos[i][dateIdx]);
      if (actual && actual.getTime() === fecha.getTime()) return i + 1;
    }
  }
  return null;
}

function enviarAlertasManuales() { return enviarAlertas_(); }

function enviarAlertas_(opciones) {
  const permitirVacio = Boolean(opciones && opciones.permitirVacio);
  const data = getAppData(), today = startDay_(new Date());
  const log = getSpreadsheet_().getSheetByName(CFG.SHEETS.alertas);
  if (!log) throw new Error('Falta la hoja Registro de Alertas.');
  ensureHeaders_(log, HEADERS.alertas);
  const lh = headerMap_(log);
  const activeTools = data.inventory.filter(t =>
    !isInactive_(t.activa) && t.grupo &&
    String(t.grupo).trim().toUpperCase() !== 'E');
  const expired = activeTools.filter(t => {
    const d = parseDate_(t.vencimiento); return d && d < today;
  });
  const upcoming = activeTools.filter(t => {
    const d = parseDate_(t.vencimiento);
    return d && d >= today && daysBetween_(today, d) <= 30;
  });
  if (!permitirVacio && !expired.length && !upcoming.length)
    return 'No hay herramientas vencidas ni próximas a vencer.';

  let htmlBody = crearCorreoMensualBonito_(expired, upcoming);
  if (!expired.length && !upcoming.length) {
    htmlBody = htmlBody.replace(
      'Los resultados se encuentran organizados por',
      'No se identificaron herramientas vencidas ni próximas a vencer. Los resultados se encuentran organizados por'
    );
  }
  enviarCorreoV4_(CFG.EMAIL_ALERTAS,
    'Autosol Salta | Reporte Mensual de Calibraciones',
    'Reporte mensual. Vencidas: ' + expired.length +
      '. Próximas a vencer: ' + upcoming.length +
      '. Planilla: ' + CFG.URL_PLANILLA,
    {htmlBody, cc: CFG.EMAIL_CC});
  // Marcar inmediatamente después de GmailApp.sendEmail: si falla
  // la escritura posterior en Sheets, se evita un segundo envío.
  if (permitirVacio) {
    const mesEnviado=Utilities.formatDate(new Date(),CFG.TZ,'yyyy-MM');
    PropertiesService.getScriptProperties().setProperty(
      'AUTOSOL_REPORTE_MENSUAL_'+mesEnviado,'ENVIADO');
  }

  // Registro principal incluso cuando el informe está vacío:
  // esta fila permite detectar que el envío mensual ocurrió.
  const mes = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM');
  const filas = [{
    'ID Alerta':'ALT-'+Utilities.getUuid().slice(0,8).toUpperCase(),
    'Tipo de Alerta':'Reporte mensual',
    'Fecha de Envío':new Date(),
    'Destinatario':CFG.EMAIL_ALERTAS,
    'Estado del Correo':'Enviado',
    'Observaciones':'Reporte mensual '+mes+' | vencidas: '+expired.length+
      ' | próximas: '+upcoming.length
  }];
  [...expired,...upcoming].forEach(t => filas.push({
    'ID Alerta':'ALT-'+Utilities.getUuid().slice(0,8).toUpperCase(),
    'Código':t.codigo,
    'Instrumento':t.instrumento,
    'Tipo de Alerta':parseDate_(t.vencimiento)<today?'Vencida':'Próxima a vencer',
    'Fecha de Envío':new Date(),
    'Destinatario':CFG.EMAIL_ALERTAS,
    'Estado del Correo':'Enviado',
    'Observaciones':'Reporte automático '+mes
  }));
  const matriz=filas.map(obj=>{
    const row=new Array(log.getLastColumn()).fill('');
    Object.keys(obj).forEach(k=>put_(row,lh,[k],obj[k]));
    return row;
  });
  log.getRange(log.getLastRow()+1,1,matriz.length,log.getLastColumn()).setValues(matriz);
  return 'Reporte mensual enviado. Vencidas: '+expired.length+
    ', próximas: '+upcoming.length+'.';
}

/**
 * Alerta puntual al cumplir 30 dias desde el envio real de una herramienta.
 * No depende de su recepcion ni del estado de calibracion: lo decisivo es
 * que exista al menos un certificado cargado para ese envio/herramienta.
 * Cada pareja ID envio + codigo recibe una unica alerta, registrada en la hoja.
 */
function verificarCertificadosPendientesCore_() {
  const ss = getSpreadsheet_();
  const se = ss.getSheetByName(CFG.SHEETS.envios);
  const sd = ss.getSheetByName(CFG.SHEETS.detalle);
  const sc = ss.getSheetByName(CFG.SHEETS.certificados);
  const sa = ss.getSheetByName(CFG.SHEETS.alertas);
  if (!se || !sd || !sc || !sa) throw new Error('Primero ejecuta Preparar / verificar hojas.');
  ensureHeaders_(sa, HEADERS.alertas);
  const envios = readObjects_(se), detalles = readObjects_(sd);
  const certificados = readObjects_(sc), alertas = readObjects_(sa);
  const hoy = startDay_(new Date());
  const enviados = new Map();
  envios.forEach(e => {
    const id = String(e['ID Envío'] || '').trim();
    if (id) enviados.set(id, e);
  });
  const certificadosConEnvio = new Set();
  const certificadosSinEnvio = [];
  certificados.forEach(c => {
    const id = String(c['ID Envío'] || '').trim();
    const codigo = identidadHerramienta_(c['Código'],c['Instrumento']);
    const url = String(c['Enlace al PDF'] || '').trim();
    if (!codigo || !url) return;
    if (id) certificadosConEnvio.add(id + '|' + codigo);
    else certificadosSinEnvio.push({codigo, fecha:parseDate_(c['Fecha de Calibración'])});
  });
  const yaAvisadas = new Set(alertas.filter(a =>
    norm_(a['Tipo de Alerta']) === norm_('Certificado pendiente 30 días') &&
    norm_(a['Estado del Correo']) === 'enviado'
  ).map(a => String(a['ID Envío'] || '').trim() + '|' + identidadHerramienta_(a['Código'],a['Instrumento'])));
  const pendientes = [];
  detalles.forEach(d => {
    const id = String(d['ID Envío'] || '').trim();
    const codigo = String(d['Código'] || '').trim();
    const instrumento=String(d['Instrumento']||'').trim();
    const clave=id+'|'+identidadHerramienta_(codigo,instrumento);
    const envio = enviados.get(id);
    if (!id || !codigo || !envio || yaAvisadas.has(clave)) return;
    const fechaEnvio = parseDate_(d['Fecha de Envío']) || parseDate_(envio['Fecha Real de Envío']);
    if (!fechaEnvio || fechaEnvio > hoy || daysBetween_(fechaEnvio, hoy) < 30) return;
    const tieneCertificado = certificadosConEnvio.has(clave) || certificadosSinEnvio.some(c =>
      c.codigo === identidadHerramienta_(codigo,instrumento) && c.fecha && c.fecha >= fechaEnvio
    );
    if (tieneCertificado) return;
    pendientes.push({id, codigo, instrumento,
      fechaEnvio, recepcion:parseDate_(d['Fecha de Recepción']) || parseDate_(envio['Fecha de Recepción'])});
  });
  if (!pendientes.length) return 'Sin certificados pendientes de alerta (30 días).';
  const htmlEscape = x => String(x || '').replace(/[&<>"']/g, ch =>
    ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
  const f = d => d ? Utilities.formatDate(d, CFG.TZ, 'dd/MM/yyyy') : 'No registrada';
  const filas = pendientes.map(p => '<tr>' +
    [p.id,p.codigo,p.instrumento,f(p.fechaEnvio),f(p.recepcion)]
      .map(c => '<td style="border:1px solid #ddd;padding:8px">' + htmlEscape(c) + '</td>').join('') + '</tr>').join('');
  const htmlBody = '<div style="font-family:Arial,sans-serif;color:#142033">' +
    '<h2>Autosol | Certificados de calibración pendientes</h2>' +
    '<p>Estas herramientas fueron enviadas hace 30 días o más y todavía no tienen un certificado registrado. ' +
    'Se incluyen incluso las herramientas cuya recepción ya fue informada.</p>' +
    '<table style="border-collapse:collapse"><tr>' +
    ['Envío','Código','Herramienta','Fecha de envío','Recepción'].map(h=>
      '<th style="background:#edf2f7;border:1px solid #ddd;padding:8px">'+h+'</th>').join('') +
    '</tr>' + filas + '</table><p><a href="' + CFG.URL_PLANILLA +
    '">Abrir hoja de cálculo de calibraciones</a></p></div>';
  enviarCorreoV4_(CFG.EMAIL_ALERTAS,
    'Autosol | Certificados pendientes luego de 30 días (' + pendientes.length + ')',
    'Hay ' + pendientes.length + ' herramienta(s) con certificado pendiente. Planilla: ' + CFG.URL_PLANILLA,
    {
      htmlBody: htmlBody,
        cc: CFG.EMAIL_CC
    });
  const ah = headerMap_(sa);
  const rows = pendientes.map(p => {
    const row = new Array(sa.getLastColumn()).fill('');
    const obs = 'Alerta única al superar 30 días desde envío real (' + f(p.fechaEnvio) +
      '). Recepción: ' + f(p.recepcion) + '. Certificado no registrado.';
    const obj = {'ID Alerta':'ALT-' + Utilities.getUuid().slice(0,8).toUpperCase(),
      'Código':p.codigo,'Instrumento':p.instrumento,'Tipo de Alerta':'Certificado pendiente 30 días',
      'Fecha de Envío':new Date(),'Destinatario':CFG.EMAIL_ALERTAS,
      'ID Envío':p.id,'Estado del Correo':'Enviado','Observaciones':obs};
    Object.keys(obj).forEach(k=>put_(row,ah,[k],obj[k]));
    return row;
  });
  sa.getRange(sa.getLastRow()+1,1,rows.length,sa.getLastColumn()).setValues(rows);
  return 'Se enviaron ' + pendientes.length + ' alertas por certificados pendientes.';
}


function instalarAlertasAutomaticas() {
  habilitarAlertasV4_();
  const funcion = 'verificarAlertasMensuales';

  const existentes = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === funcion);

  // Si ya existe, no lo elimina ni lo duplica.
  if (existentes.length === 1) {
    return 'El disparador diario ya está instalado.\n\n' +
      'Función: ' + funcion + '\n' +
      'Horario aproximado: 08:00 a 09:00\n' +
      'Zona horaria: ' + CFG.TZ + '\n\n' +
      'Revisá Ejecuciones para confirmar que funcione.';
  }

  // Crear antes de eliminar duplicados.
  const nuevo = ScriptApp.newTrigger(funcion)
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .inTimezone(CFG.TZ)
    .create();

  // Conservar solo el disparador recién creado.
  existentes.forEach(t => ScriptApp.deleteTrigger(t));

  return 'Alertas automáticas instaladas correctamente.\n\n' +
    'Función: ' + funcion + '\n' +
    'Horario aproximado: 08:00 a 09:00\n' +
    'Zona horaria: ' + CFG.TZ + '\n\n' +
    'Identificador: ' + nuevo.getUniqueId();
}



function verificarAlertasMensuales() {
  const errores = [];

  // Ejecutar todos los días: el control de certificados no depende
  // de la fecha en que se envía el informe mensual.
  try {
    actualizarEstadosInventario_(
      getSpreadsheet_().getSheetByName(CFG.SHEETS.inventario)
    );
  } catch (e) {
    errores.push('Estados: ' + e.message);
    console.error('Error actualizando estados:', e);
  }

  // Envío mensual: día 1 o lunes siguiente si cae sábado/domingo.
  // Recuperación: si falla ese día, reintentar hasta el día 10.
  // El control de duplicados está en enviarReporteMensualSiPendiente_().
  const partes = Utilities.formatDate(
    new Date(), CFG.TZ, 'yyyy-MM-dd'
  ).split('-').map(Number);
  const [anio, mes, dia] = partes;
  const primerHabil = firstBusinessDay_(anio, mes - 1);

  
  const diaSemana = new Date(
    Date.UTC(anio, mes - 1, dia)
  ).getUTCDay();

  const esDiaHabil = diaSemana >= 1 && diaSemana <= 5;

  if (
    esDiaHabil &&
    dia >= primerHabil &&
    dia <= 10
  ) {

    try {
      const resultado = enviarReporteMensualSiPendiente_();
      console.log('Control mensual: ' + resultado);
    } catch (e) {
      errores.push('Reporte mensual: ' + e.message);
      console.error('Error enviando reporte mensual:', e);
    }
  }

  if (errores.length) throw new Error(errores.join(' | '));
  return 'Verificación diaria completada.';
}


function firstBusinessDay_(y, m) {
  const d = new Date(y, m, 1);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
  return d.getDate();
}

// FUNCIONES AUXILIARES Y SANEAMIENTO DE FECHAS DE SERVIDOR A CLIENTE
function sanitizeDates_(obj) {
  if (obj === null || obj === undefined) return obj;
  if (obj instanceof Date) {
    return isNaN(obj.getTime()) ? '' : dateOut_(obj);
  }
  if (Array.isArray(obj)) {
    return obj.map(sanitizeDates_);
  }
  if (typeof obj === 'object') {
    const out = {};
    for (const k in obj) {
      if (Object.prototype.hasOwnProperty.call(obj, k)) {
        out[k] = sanitizeDates_(obj[k]);
      }
    }
    return out;
  }
  return obj;
}

function sheet_(name) { return getSpreadsheet_().getSheetByName(name); }
function norm_(s) { return String(s ?? '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[º°]/g, '').replace(/\s+/g, ' ').trim(); }
function lowerMap_(o) {
  const x = {};
  Object.keys(o || {}).forEach(k => {
    const key = norm_(k);
    if (!(key in x) || (x[key] === '' && o[k] !== '')) x[key] = o[k];
  });
  return x;
}
function isInactive_(v) { return ['no', 'suspendida', 'suspendido', 'baja', 'inactiva'].includes(norm_(v)); }
function isReceived_(s) { return ['recibido', 'recibida', 'finalizado', 'cerrado'].includes(norm_(s)); }
function startDay_(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }
function addMonths_(d, m) { const x = new Date(d), day = x.getDate(); x.setDate(1); x.setMonth(x.getMonth() + Number(m)); const last = new Date(x.getFullYear(), x.getMonth() + 1, 0).getDate(); x.setDate(Math.min(day, last)); return x; }
function addDays_(d, days) { const x = new Date(d); x.setDate(x.getDate() + Number(days)); return x; }
function daysBetween_(a, b) { return Math.round((b - a) / 86400000); }

function parseDate_(val) {
  const v = val;
  if (!v) return null;
  if (v instanceof Date && !isNaN(v.getTime())) {
    return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  }

  const s = String(v).trim();
  if (!s || s.startsWith('#')) return null;

  // Formato argentino dd/mm/yyyy, dd-mm-yyyy o dd.mm.yyyy.
  const m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if (m) {
    const day = Number(m[1]);
    const month = Number(m[2]) - 1;
    const year = Number(m[3]);
    const d = new Date(year, month, day);
    return d.getFullYear() === year && d.getMonth() === month && d.getDate() === day ? d : null;
  }

  // Formato ISO yyyy-mm-dd (el que envían los campos date del HTML).
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) {
    const year = Number(iso[1]), month = Number(iso[2]) - 1, day = Number(iso[3]);
    const d = new Date(year, month, day);
    return d.getFullYear() === year && d.getMonth() === month && d.getDate() === day ? d : null;
  }

  const d = new Date(s);
  return (isNaN(d) || isNaN(d.getTime()))
    ? null
    : new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function dateOut_(d) {
  if (!d) return '';
  const parsed = parseDate_(d);
  if (!parsed) return '';
  return Utilities.formatDate(parsed, CFG.TZ, 'yyyy-MM-dd');
}

function headerMap_(sh) {
  // Para el inventario se ignoran por completo las columnas AG en adelante.
  const numCols = sh.getName() === CFG.SHEETS.inventario
    ? HEADERS.inventario.length
    : Math.max(1, sh.getLastColumn());
  const vals = sh.getRange(1, 1, 1, numCols).getDisplayValues()[0];
  const map = {};
  vals.forEach((h, i) => {
    const key = norm_(h);
    // Conservar la primera aparición; nunca tomar una columna duplicada posterior.
    if (key && map[key] === undefined) map[key] = i;
  });
  return map;
}

function findHeaderIndex_(map, candidates) {
  // Cuando existen variantes duplicadas, se conserva la columna original
  // (la situada más a la izquierda).
  const indices = candidates.map(c => map[norm_(c)]).filter(x => x !== undefined);
  return indices.length ? Math.min(...indices) : -1;
}

function findRowBy_(sh, hMap, candidates, val) {
  const idx = findHeaderIndex_(hMap, candidates);
  if (idx === -1) return null;
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idx]) === String(val)) return i + 1;
  }
  return null;
}

function setCell_(rowVals, hMap, candidates, val) {
  const idx = findHeaderIndex_(hMap, candidates);
  if (idx !== -1) rowVals[idx] = val;
}

function getCell_(rowVals, hMap, candidates) {
  const idx = findHeaderIndex_(hMap, candidates);
  if (idx === -1) return '';
  return rowVals[idx];
}

function put_(row, map, candidates, val) {
  const idx = findHeaderIndex_(map, candidates);
  if (idx !== -1) row[idx] = val;
}

function val_(map, candidates) {
  for (const c of candidates) {
    const idx = map[norm_(c)];
    if (idx !== undefined && idx !== '') return idx;
  }
  return '';
}

function readObjects_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  // Para "Herramientas Especiales", leer exclusivamente las 32 columnas reales.
  const cols = sh.getName() === CFG.SHEETS.inventario
    ? HEADERS.inventario.length
    : sh.getLastColumn();
  if (cols < 1) return [];
  const values = sh.getRange(1, 1, sh.getLastRow(), cols).getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h == null ? '' : h).trim());
  return values.slice(1)
    .filter(row => row.some(c => c !== '' && c !== null))
    .map(row => {
      const obj = {};
      headers.forEach((header, i) => {
        if (!header) return;
        let value = row[i];
        if (value instanceof Date) value = isNaN(value.getTime()) ? '' : dateOut_(value);
        if (!(header in obj) || (obj[header] === '' && value !== '')) obj[header] = value;
      });
      return obj;
    });
}

function identidadHerramienta_(codigo, instrumento) {
  return norm_(codigo) + '||' + norm_(instrumento);
}
function buscarHerramientaUnica_(sh, codigo, instrumento) {
  if (!sh || sh.getLastRow() < 2) throw new Error('Inventario vacío.');
  const map = headerMap_(sh);
  const rows = sh.getRange(2, 1, sh.getLastRow()-1, HEADERS.inventario.length).getValues();
  const matches = rows.map((r,i)=>({r,fila:i+2})).filter(x=>
    norm_(getCell_(x.r,map,['Código / N.º de Serie']))===norm_(codigo) &&
    (!instrumento || norm_(getCell_(x.r,map,['Instrumento de Prueba']))===norm_(instrumento))
  );
  if (matches.length!==1) throw new Error(
    matches.length ? 'El código '+codigo+' corresponde a varias herramientas. Seleccioná también el instrumento.'
                   : 'No se encontró la herramienta: '+codigo+' / '+(instrumento||'')
  );
  return matches[0].fila;
}

function findInventoryRow_(sh, codigo) {
  if (!sh || sh.getLastRow() < 2) return null;
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.inventario.length).getValues();
  const map = headerMap_(sh);
  const indices = ['Código / N.º de Serie', 'Código / N° Serie', 'Código / Nº Serie', 'Código']
    .map(key => map[norm_(key)]).filter(idx => idx !== undefined);
  if (!indices.length) return null;
  for (let i = 0; i < data.length; i++) {
    if (indices.some(idx => norm_(data[i][idx]) === norm_(codigo))) return i + 2;
  }
  return null;
}

function getCellFromSheet_(sh, row, map, candidates) {
  const idx = findHeaderIndex_(map, candidates);
  if (idx === -1) return '';
  return sh.getRange(row, idx + 1).getValue();
}

function setCellInSheet_(sh, row, map, candidates, val) {
  const idx = findHeaderIndex_(map, candidates);
  if (idx !== -1) sh.getRange(row, idx + 1).setValue(val);
}

function getOrCreateFolder_(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

function guessContentType_(filename) {
  const ext = filename.split('.').pop().toLowerCase();
  if (ext === 'pdf') return 'application/pdf';
  if (ext === 'png') return 'image/png';
  if (ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  return 'application/octet-stream';
}

function validate_(obj, keys) {
  keys.forEach(k => { if (!obj[k] || String(obj[k]).trim() === '') throw new Error('Falta el campo obligatorio: ' + k); });
}

function appendHistory_(data, calDate) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(CFG.SHEETS.historial);
  if (!sh) throw new Error('No se encontró la hoja de historial.');
  ensureHeaders_(sh, HEADERS.historial);
  if (findHistoryRow_(sh, data.codigo, calDate, data.instrumento)) return;
  const h = headerMap_(sh);
  const row = new Array(sh.getLastColumn()).fill('');
  const record = {
    'Código / N° Serie': data.codigo,
    'Instrumento de Prueba': data.instrumento || '',
    'Marca': data.marca || '', 'Rango': data.rango || '',
    'Modelo / Serie': data.modelo || '', 'Medición': data.medicion || '',
    'Tolerancias': data.tolerancias || '',
    'Tipo de control': data.tipoControl || 'Calibración',
    'Intervalo de medición (meses)': data.intervalo || '',
    'Verificación a través de': data.verificacion || (data.grupo === 'E' ? 'Concesionario' : 'Ente autorizado'),
    'Fecha de calibración': calDate
  };
  Object.entries(record).forEach(([key, value]) => {
    if (key === 'Código / N° Serie') put_(row, h, ['Código / N° Serie','Código / N.º de Serie', 'Código'], value);
    else put_(row, h, [key], value);
  });
  sh.appendRow(row);
}

/** Diagnóstico de sólo lectura. Nunca crea, mueve ni elimina columnas. */
function diagnosticarConexion() {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(CFG.SHEETS.inventario);
  if (!sh) throw new Error('No existe la hoja de inventario "' + CFG.SHEETS.inventario + '"');
  validarEstructuraInventario_(sh);
  const data = getAppData();
  const extras = auditarColumnasAdicionales_(sh);
  const resultado = {
    planilla: ss.getName(),
    hojaInventario: sh.getName(),
    encabezadosOriginales: 'A1:AF1 (32 columnas, validados)',
    filasDeDatos: Math.max(0, sh.getLastRow() - 1),
    herramientasLeidas: data.inventory.length,
    totalEnHTML: data.counts.total,
    primeraHerramienta: data.inventory.length ? data.inventory[0].codigo : '(ninguna)',
    columnasAdicionales: extras,
    nota: 'No se modificaron datos ni se crearon columnas.'
  };
  Logger.log(JSON.stringify(resultado, null, 2));
  return resultado;
}

/** Reporta AB en adelante y si contienen información. NO borra nada. */
function auditarColumnasAdicionales_(sh) {
  const primeraExtra = HEADERS.inventario.length + 1;
  const ultima = sh.getLastColumn();
  if (ultima < primeraExtra) return [];
  const filas = Math.max(1, sh.getLastRow());
  const matriz = sh.getRange(1, primeraExtra, filas, ultima - primeraExtra + 1).getDisplayValues();
  return matriz[0].map((encabezado, j) => ({
    columna: columnaALetra_(primeraExtra + j),
    encabezado: encabezado,
    celdasConDatosDebajo: matriz.slice(1).filter(f => String(f[j] || '').trim() !== '').length
  }));
}

function crearCorreoMensualBonito_(expired, upcoming) {
  const hoy = Utilities.formatDate(
    new Date(), CFG.TZ, 'dd/MM/yyyy'
  );

  const escHtml = valor => String(valor ?? '')
    .replace(/[&<>"']/g, c => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;'
    }[c]));

  const fecha = valor => {
    const d = parseDate_(valor);
    return d
      ? Utilities.formatDate(d, CFG.TZ, 'dd/MM/yyyy')
      : 'Sin fecha';
  };

  const grupos = [...new Set(
    [...expired, ...upcoming]
      .map(t => String(t.grupo || '').trim().toUpperCase())
      .filter(Boolean)
  )].sort();

  const fila = (t, vencida) => {
    const color = vencida ? '#b91c1c' : '#a16207';
    const fondo = vencida ? '#fee2e2' : '#fef3c7';
    const estado = vencida ? 'Vencido' : 'Por vencer';

    return `
      <tr>
        <td style="padding:12px;border-bottom:1px solid #e5e7eb">
          <strong style="color:#14233b">
            ${escHtml(t.instrumento || 'Sin nombre')}
          </strong>
          <div style="font-size:12px;color:#64748b;margin-top:4px">
            ${escHtml(t.codigo || '')}
          </div>
        </td>

        <td style="padding:12px;border-bottom:1px solid #e5e7eb;
                   color:#334155;white-space:nowrap">
          ${fecha(t.vencimiento)}
        </td>

        <td style="padding:12px;border-bottom:1px solid #e5e7eb">
          <span style="display:inline-block;background:${fondo};
                       color:${color};font-size:12px;font-weight:bold;
                       padding:6px 10px;border-radius:12px;
                       white-space:nowrap">
            ${estado}
          </span>
        </td>
      </tr>
    `;
  };

  const tabla = (items, vencida) => {
    if (!items.length) return '';

    const ordenados = items.slice().sort((a, b) => {
      const da = parseDate_(a.vencimiento);
      const db = parseDate_(b.vencimiento);
      return (da ? da.getTime() : 0) -
             (db ? db.getTime() : 0);
    });

    return `
      <div style="margin:18px 0">
        <div style="font-size:13px;font-weight:bold;
                    color:${vencida ? '#b91c1c' : '#a16207'};
                    margin-bottom:8px">
          ${vencida ? 'VENCIDAS' : 'PRÓXIMAS A VENCER'}
          (${items.length})
        </div>

        <table role="presentation" width="100%"
               cellpadding="0" cellspacing="0"
               style="border-collapse:collapse;font-size:13px">
          <tr style="background:#f1f5f9;color:#475569">
            <th align="left" style="padding:10px">Herramienta</th>
            <th align="left" style="padding:10px">Vencimiento</th>
            <th align="left" style="padding:10px">Estado</th>
          </tr>
          ${ordenados.map(t => fila(t, vencida)).join('')}
        </table>
      </div>
    `;
  };

  const secciones = grupos.map(grupo => {
    const v = expired.filter(
      t => String(t.grupo || '').trim().toUpperCase() === grupo
    );

    const p = upcoming.filter(
      t => String(t.grupo || '').trim().toUpperCase() === grupo
    );

    return `
      <div style="margin-top:26px;padding-top:18px;
                  border-top:2px solid #e2e8f0">
        <h2 style="margin:0;color:#14233b;font-size:19px">
          Grupo ${escHtml(grupo)}
        </h2>
        <p style="color:#64748b;font-size:12px;margin:5px 0">
          ${v.length + p.length} herramienta(s) que requieren seguimiento
        </p>

        ${tabla(v, true)}
        ${tabla(p, false)}
      </div>
    `;
  }).join('');

  return `
    <div style="margin:0;padding:25px 10px;
                background:#f1f5f9;font-family:Arial,sans-serif">

      <table role="presentation" align="center" cellpadding="0"
             cellspacing="0" width="100%"
             style="max-width:720px;background:#ffffff;
                    border-collapse:collapse">

        <tr>
          <td style="padding:30px;background:#14233b">
            <div style="font-size:12px;letter-spacing:2px;
                        font-weight:bold;color:#93c5fd">
              AUTOSOL · CALIDAD
            </div>
            <h1 style="color:#ffffff;font-size:25px;
                       margin:12px 0 6px">
              Informe mensual de calibraciones
            </h1>
            <div style="color:#cbd5e1;font-size:13px">
              Control y seguimiento de herramientas · ${hoy}
            </div>
          </td>
        </tr>

        <tr>
          <td style="padding:26px">

            <p style="font-size:14px;color:#475569;line-height:1.6">
              Se informa el estado de las herramientas que
              requieren seguimiento de calibración.
              Los resultados se encuentran organizados por
              grupo de envío para facilitar su gestión.
            </p>

            <table role="presentation" width="100%" cellpadding="0"
                   cellspacing="8" style="margin:18px 0">
              <tr>
                <td width="50%"
                    style="background:#fef2f2;padding:20px">
                  <div style="color:#991b1b;font-size:12px">
                    HERRAMIENTAS VENCIDAS
                  </div>
                  <div style="font-size:30px;font-weight:bold;
                              color:#b91c1c;margin-top:6px">
                    ${expired.length}
                  </div>
                </td>

                <td width="50%"
                    style="background:#fffbeb;padding:20px">
                  <div style="color:#92400e;font-size:12px">
                    PRÓXIMAS A VENCER
                  </div>
                  <div style="font-size:30px;font-weight:bold;
                              color:#a16207;margin-top:6px">
                    ${upcoming.length}
                  </div>
                </td>
              </tr>
            </table>

            ${secciones}

            <div style="margin-top:30px;text-align:center">
              <a href="${CFG.URL_PLANILLA}"
                 style="display:inline-block;background:#2563eb;
                        color:#ffffff;text-decoration:none;
                        padding:14px 22px;border-radius:6px;
                        font-weight:bold;font-size:13px">
                Abrir planilla de calibraciones
              </a>
            </div>

            <p style="color:#64748b;font-size:12px;
                      line-height:1.6;margin-top:24px">
              Por favor, gestionar las herramientas vencidas
              y programar las próximas calibraciones.
              Registrar los envíos y adjuntar los certificados
              correspondientes en el sistema.
            </p>
          </td>
        </tr>

        <tr>
          <td style="background:#f8fafc;padding:18px 26px;
                     border-top:1px solid #e2e8f0;
                     color:#94a3b8;font-size:11px;text-align:center">
            AUTOSOL S.R.L. · Gestión de Calidad
            <div style="margin-top:5px">
              Notificación automática de calibraciones
            </div>
          </td>
        </tr>
      </table>
    </div>
  `;
}

/* AUTOSOL - Confirmaciones, historial de operaciones y reversión controlada.
   Cada operación conserva copia lógica de las filas de la herramienta.
   Los PDF originales de Drive nunca se eliminan. */
const AUDITORIA_TIPOS_ = ['alta','actualización','calibración','certificado','envío'];
function asegurarAuditoria_(){
  const ss=getSpreadsheet_();let sh=ss.getSheetByName(CFG.SHEETS.auditoria);
  if(!sh)sh=ss.insertSheet(CFG.SHEETS.auditoria);
  ensureHeaders_(sh,HEADERS.auditoria);sh.setFrozenRows(1);return sh;
}
function serializarValor_(x){
  if(x instanceof Date)return {__fecha:x.getTime()};
  return x===undefined||x===null?'':x;
}
function deserializarValor_(x){
  return x && typeof x==='object' && x.__fecha!==undefined?new Date(x.__fecha):x;
}
function valoresSerializados_(v){return v.map(serializarValor_);}
function claveHistorial_(r,h){
  const code=getCell_(r,h,['Código / N° Serie','Código / N.º de Serie']);
  const ins=getCell_(r,h,['Instrumento de Prueba']);
  const date=parseDate_(getCell_(r,h,['Fecha de calibración']));
  return identidadHerramienta_(code,ins)+'|'+(date?dateOut_(date):'SIN_FECHA');
}
function captarFilas_(sh,codigo,instrumento,tipo){
  if(!sh||sh.getLastRow()<2)return [];
  const h=headerMap_(sh), data=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();
  const colCode=tipo==='historial'?['Código / N° Serie','Código / N.º de Serie']:['Código'];
  return data.map((values,i)=>({values,i:i+2})).filter(x=>{
    const c=getCell_(x.values,h,colCode);
    const t=getCell_(x.values,h,['Instrumento','Instrumento de Prueba']);
    return norm_(c)===norm_(codigo) && norm_(t)===norm_(instrumento);
  }).map(x=>({
    key: tipo==='historial'?claveHistorial_(x.values,h):String(getCell_(x.values,h,[tipo==='certificados'?'ID Certificado':tipo==='detalle'?'ID Detalle':'ID Cambio'])),
    values:valoresSerializados_(x.values)
  }));
}
function capturarEstadoOperacion_(codigo,instrumento){
  const ss=getSpreadsheet_(),inv=ss.getSheetByName(CFG.SHEETS.inventario);
  const r=(()=>{try{return buscarHerramientaUnica_(inv,codigo,instrumento);}catch(e){if(/no existe|no se encontr/i.test(String(e.message)))return null;throw e;}})();
  const row=r?valoresSerializados_(inv.getRange(r,1,1,HEADERS.inventario.length).getValues()[0]):null;
  return {
    inv:row,
    historial:captarFilas_(ss.getSheetByName(CFG.SHEETS.historial),codigo,instrumento,'historial'),
    certificados:captarFilas_(ss.getSheetByName(CFG.SHEETS.certificados),codigo,instrumento,'certificados'),
    detalle:captarFilas_(ss.getSheetByName(CFG.SHEETS.detalle),codigo,instrumento,'detalle'),
    intervalos:captarFilas_(ss.getSheetByName(CFG.SHEETS.intervalos),codigo,instrumento,'intervalos')
  };
}
function iguales_(a,b){return JSON.stringify(a)===JSON.stringify(b);}
function guardarAuditoria_(tipo,data,antes,despues,detalle,idEnvio){
  if(iguales_(antes,despues))return null;
  const sh=asegurarAuditoria_(),h=headerMap_(sh),r=new Array(sh.getLastColumn()).fill('');
  const id='OP-'+Utilities.getUuid().slice(0,12).toUpperCase();
  const reg={
    'ID Operación':id,'Fecha':new Date(),
    'Usuario':Session.getActiveUser().getEmail()||'No disponible',
    'Acción':tipo,'Código':data.codigo,'Instrumento':data.instrumento,
    'ID Envío':idEnvio||'',
    'Descripción':detalle||'', 'Estado':'Aplicado',
    'Instantánea Anterior':JSON.stringify(antes),
    'Instantánea Posterior':JSON.stringify(despues)
  };
  Object.entries(reg).forEach(([k,v])=>put_(r,h,[k],v));
  // Cada celda tiene máximo 50.000 caracteres en Sheets.
  if(String(reg['Instantánea Anterior']).length>48000 || String(reg['Instantánea Posterior']).length>48000)
    throw new Error('La operación terminó, pero la instantánea excede el límite de auditoría. Contactá a Calidad; no repitas la operación.');
  sh.appendRow(r);return id;
}
function ejecutarAuditado_(tipo,data,core,detalle,idEnvio){
  asegurarAuditoria_();
  const antes=capturarEstadoOperacion_(data.codigo,data.instrumento);
  const mensaje=core(data);
  const despues=capturarEstadoOperacion_(data.codigo,data.instrumento);
  const id=guardarAuditoria_(tipo,data,antes,despues,detalle||mensaje,idEnvio);
  return mensaje+(id?' [Registro: '+id+']':'');
}
function registrarHerramienta(data){return ejecutarAuditado_('alta',data,_registrarHerramientaCore_,'Alta de herramienta');}
function actualizarDatosHerramienta(data){return ejecutarAuditado_('actualización',data,_actualizarDatosHerramientaCore_,'Modificación de parámetros/circular');}
function registrarCalibracion(data){return ejecutarAuditado_('calibración',data,_registrarCalibracionCore_,'Nueva calibración');}
function subirCertificado(data){return ejecutarAuditado_('certificado',data,_subirCertificadoCore_,'PDF cargado y calibración actualizada',data.idEnvio);}
function crearEnvio(data){
  asegurarAuditoria_();
  const items=data.items.map(x=>typeof x==='string'?{codigo:x,instrumento:''}:x);
  const anteriores=items.map(x=>capturarEstadoOperacion_(x.codigo,x.instrumento));
  const msg=_crearEnvioCore_(data);
  const id=(String(msg).match(/ENV-[A-Z0-9]+/)||[])[0]||'';
  items.forEach((x,i)=>guardarAuditoria_('envío',x,anteriores[i],capturarEstadoOperacion_(x.codigo,x.instrumento),
    'Herramienta incorporada al envío '+id,id));
  return msg;
}
function actualizarEnvio(data){
  asegurarAuditoria_();
  const cc=Array.isArray(data.certificados)?data.certificados:[];
  const anteriores=cc.map(x=>capturarEstadoOperacion_(x.codigo,x.instrumento));
  const res=_actualizarEnvioCore_(data);
  cc.forEach((x,i)=>{
    const posterior=capturarEstadoOperacion_(x.codigo,x.instrumento);
    // Revertir el certificado NO debe anular la recepción física del laboratorio.
    const anterior=anteriores[i];
    anterior.detalle=posterior.detalle;
    if(anterior.inv && posterior.inv) anterior.inv[25]=posterior.inv[25];
    guardarAuditoria_('certificado',x,anterior,posterior,
      'Certificado asociado a recepción '+data.idEnvio,data.idEnvio);
  });
  return res;
}
function listarOperacionesHerramienta(data){
  const sh=asegurarAuditoria_(),rows=readObjects_(sh), codigo=norm_(data.codigo),inst=norm_(data.instrumento);
  return rows.filter(x=>norm_(x['Código'])===codigo && norm_(x['Instrumento'])===inst)
    .slice(-40).reverse().map(x=>({
      id:x['ID Operación'],tipo:x['Acción'],fecha:x['Fecha'],descripcion:x['Descripción'],
      estado:x['Estado'],idEnvio:x['ID Envío']||''
    }));
}
function buscarFilaSnapshot_(sh,tipo,key){
  if(!sh||sh.getLastRow()<2)return null;
  const h=headerMap_(sh),rows=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();
  const c=tipo==='historial'?null:tipo==='certificados'?'ID Certificado':tipo==='detalle'?'ID Detalle':'ID Cambio';
  for(let i=0;i<rows.length;i++){
    const k=tipo==='historial'?claveHistorial_(rows[i],h):String(getCell_(rows[i],h,[c]));
    if(k===key)return i+2;
  }
  return null;
}
function restaurarColeccion_(sh,tipo,antes,despues){
  const mAntes=new Map(antes.map(x=>[x.key,x]));
  const mDespues=new Map(despues.map(x=>[x.key,x]));
  // Eliminar registros creados por la operación.
  for(const [k] of mDespues){if(!mAntes.has(k)){
    const row=buscarFilaSnapshot_(sh,tipo,k);if(row)sh.deleteRow(row);
  }}
  // Recuperar los registros previos y su posición lógica (no la fila original).
  for(const [k,x] of mAntes){
    const vals=x.values.map(deserializarValor_);
    const row=buscarFilaSnapshot_(sh,tipo,k);
    if(row)sh.getRange(row,1,1,vals.length).setValues([vals]);
    else sh.getRange(sh.getLastRow()+1,1,1,vals.length).setValues([vals]);
  }
}
function validarInstantanea_(codigo,instrumento,antes,despues){
  const actual=capturarEstadoOperacion_(codigo,instrumento);
  const campos=['historial','certificados','detalle','intervalos'];
  for(const campo of campos){if(!iguales_(actual[campo],despues[campo]))
    throw new Error('Hay modificaciones posteriores en '+campo+'. No se puede revertir automáticamente.');}
  // Comparar únicamente campos que cambió la operación, no estados recalculados cada día.
  if((actual.inv===null)!==(despues.inv===null))throw new Error('El registro maestro fue cambiado.');
  if(actual.inv && despues.inv){
    for(let i=0;i<despues.inv.length;i++){
      if(i===26||i===27)continue; // Estados automáticos AG? Se calculan posteriormente.
      if(!iguales_(antes.inv&&antes.inv[i],despues.inv[i]) && !iguales_(actual.inv[i],despues.inv[i]))
        throw new Error('La herramienta se modificó después del registro. No se permite revertir encima de otros cambios.');
    }
  }
}
function recalcularGrupoEnvio_(id){
  const ss=getSpreadsheet_(),env=ss.getSheetByName(CFG.SHEETS.envios),detalle=ss.getSheetByName(CFG.SHEETS.detalle),eh=headerMap_(env);
  const r=findRowBy_(env,eh,['ID Envío'],id);if(!r)return;
  const miembros=readObjects_(detalle).filter(x=>String(x['ID Envío'])===id);
  if(!miembros.length){env.deleteRow(r);return;}
  const inv=ss.getSheetByName(CFG.SHEETS.inventario),ih=headerMap_(inv),grupos=[];
  miembros.forEach(x=>{const ir=buscarHerramientaUnica_(inv,x['Código'],x['Instrumento']);const g=String(getCellFromSheet_(inv,ir,ih,['Grupo de Envío'])||'Sin grupo');if(!grupos.includes(g))grupos.push(g);});
  setCellInSheet_(env,r,eh,['Grupo de Envío'],grupos.sort().join(', '));
  setCellInSheet_(env,r,eh,['Tipo de Verificación'],grupos.every(x=>x==='E')?'Concesionario':grupos.includes('E')?'Mixto':'Ente autorizado');
}
/**
 * Reversiones de campañas: no se compara el conjunto completo de detalles.
 * Solamente se inspecciona el registro exacto de la herramienta y su envío.
 * Nunca se anula un envío real, una recepción o certificados existentes.
 */
function validarCampaniaSinMovimientos_(idEnvio, elementos) {
  const ss = getSpreadsheet_();
  const envioSh = ss.getSheetByName(CFG.SHEETS.envios);
  const detalleSh = ss.getSheetByName(CFG.SHEETS.detalle);
  const certSh = ss.getSheetByName(CFG.SHEETS.certificados);
  const eh = headerMap_(envioSh);
  const fila = findRowBy_(envioSh, eh, ['ID Envío'], idEnvio);
  if (!fila) throw new Error('No existe la campaña ' + idEnvio + '.');
  const estado = norm_(getCellFromSheet_(envioSh, fila, eh, ['Estado del Envío']));
  const fechaEnvio = getCellFromSheet_(envioSh, fila, eh, ['Fecha Real de Envío']);
  const fechaRec = getCellFromSheet_(envioSh, fila, eh, ['Fecha de Recepción']);
  if (fechaEnvio || fechaRec || (estado && !['pendiente', 'programado', 'programada'].includes(estado))) {
    throw new Error('La campaña ya tiene un envío real, una recepción o un estado avanzado. No se permite revertirla automáticamente.');
  }
  const todos = readObjects_(detalleSh).filter(d => String(d['ID Envío']) === String(idEnvio));
  const certs = readObjects_(certSh);
  elementos.forEach(item => {
    const matches = todos.filter(d => identidadHerramienta_(d['Código'], d['Instrumento']) === identidadHerramienta_(item.codigo, item.instrumento));
    if (matches.length !== 1) throw new Error('No se encontró un detalle único para ' + item.codigo + ' / ' + item.instrumento + '.');
    const d = matches[0];
    if (parseDate_(d['Fecha de Envío']) || parseDate_(d['Fecha de Recepción']) ||
        !['', 'pendiente', 'pendiente de envio', 'programado'].includes(norm_(d['Estado Individual']))) {
      throw new Error('La herramienta ' + item.codigo + ' registra un envío o recepción. No se puede quitar automáticamente.');
    }
    if (certs.some(c => String(c['ID Envío']) === String(idEnvio) &&
       identidadHerramienta_(c['Código'], c['Instrumento']) === identidadHerramienta_(item.codigo, item.instrumento))) {
      throw new Error('La herramienta ' + item.codigo + ' tiene certificados asociados. Primero se debe revisar esa documentación.');
    }
  });
  return {fila, todos};
}

function auditoriasPosteriores_(operaciones, indice, codigo, instrumento) {
  return operaciones.slice(indice + 1).some(o =>
    norm_(o['Código']) === norm_(codigo) &&
    norm_(o['Instrumento']) === norm_(instrumento) &&
    norm_(o['Estado']) === 'aplicado'
  );
}

function buscarAuditoriaEnvio_(operaciones, idEnvio, codigo, instrumento) {
  const indices = [];
  operaciones.forEach((o, i) => {
    if (norm_(o['Acción']) === 'envio' &&
        String(o['ID Envío']) === String(idEnvio) &&
        norm_(o['Código']) === norm_(codigo) &&
        norm_(o['Instrumento']) === norm_(instrumento) &&
        norm_(o['Estado']) === 'aplicado') indices.push(i);
  });
  if (indices.length !== 1) throw new Error('No existe una única operación activa de incorporación para la herramienta en esta campaña.');
  return indices[0];
}

function restaurarCamposInventarioEnvio_(registroAuditoria) {
  const antes = JSON.parse(String(registroAuditoria['Instantánea Anterior']));
  const despues = JSON.parse(String(registroAuditoria['Instantánea Posterior']));
  if (!antes.inv || !despues.inv) return;
  const inv = getSpreadsheet_().getSheetByName(CFG.SHEETS.inventario);
  const fila = buscarHerramientaUnica_(inv, registroAuditoria['Código'], registroAuditoria['Instrumento']);
  // Y: fecha programada; Z: fecha real. Se modifican solo si siguen teniendo
  // el valor que la incorporación original dejó registrado.
  [24, 25].forEach(i => {
    if (!iguales_(antes.inv[i], despues.inv[i])) {
      const actual = serializarValor_(inv.getRange(fila, i + 1).getValue());
      if (!iguales_(actual, despues.inv[i])) {
        throw new Error('La fecha de envío de la herramienta fue modificada después de crear la campaña. Revisión manual necesaria.');
      }
      inv.getRange(fila, i + 1).setValue(deserializarValor_(antes.inv[i]));
    }
  });
}

function marcarAuditoriaRevertida_(sh, fila, motivo) {
  const h = headerMap_(sh);
  setCellInSheet_(sh, fila, h, ['Estado'], 'Revertido');
  setCellInSheet_(sh, fila, h, ['Fecha Reversión'], new Date());
  setCellInSheet_(sh, fila, h, ['Usuario Reversión'], Session.getActiveUser().getEmail() || 'No disponible');
  setCellInSheet_(sh, fila, h, ['Motivo Reversión'], String(motivo).trim());
}

function quitarHerramientaDeCampania(data) {
  validate_(data, ['idEnvio', 'codigo', 'instrumento', 'motivo']);
  const operaciones = readObjects_(asegurarAuditoria_());
  const i = buscarAuditoriaEnvio_(operaciones, data.idEnvio, data.codigo, data.instrumento);
  return revertirOperacionHerramienta({idOperacion: operaciones[i]['ID Operación'], motivo: data.motivo});
}

function revertirCampaniaCompleta(data) {
  validate_(data, ['idEnvio', 'motivo']);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_(), auditSh = asegurarAuditoria_();
    const envSh = ss.getSheetByName(CFG.SHEETS.envios);
    const detSh = ss.getSheetByName(CFG.SHEETS.detalle);
    const operaciones = readObjects_(auditSh);
    const miembros = readObjects_(detSh)
      .filter(d => String(d['ID Envío']) === String(data.idEnvio));
    if (!miembros.length) throw new Error('La campaña no tiene herramientas asociadas o ya fue revertida.');
    validarCampaniaSinMovimientos_(data.idEnvio,
      miembros.map(d => ({codigo:d['Código'], instrumento:d['Instrumento']})));
    const auditorias = miembros.map(d => {
      const i = buscarAuditoriaEnvio_(operaciones, data.idEnvio, d['Código'], d['Instrumento']);
      if (auditoriasPosteriores_(operaciones, i, d['Código'], d['Instrumento']))
        throw new Error('Hay una operación posterior en ' + d['Código'] + ' / ' + d['Instrumento'] + '. No se modificó la campaña.');
      return operaciones[i];
    });
    // Validar inventarios antes de comenzar a borrar registros.
    auditorias.forEach(a => {
      const antes = JSON.parse(String(a['Instantánea Anterior']));
      const despues = JSON.parse(String(a['Instantánea Posterior']));
      if (!antes.inv || !despues.inv) return;
      const inv = ss.getSheetByName(CFG.SHEETS.inventario);
      const fila = buscarHerramientaUnica_(inv,a['Código'],a['Instrumento']);
      [24,25].forEach(j => {
        if (!iguales_(antes.inv[j],despues.inv[j]) &&
            !iguales_(serializarValor_(inv.getRange(fila,j+1).getValue()),despues.inv[j]))
          throw new Error('Cambió una fecha de envío de ' + a['Código'] + '. No se modificó la campaña.');
      });
    });
    // Primero se retiran los detalles de este envío únicamente.
    const dh = headerMap_(detSh);
    const idx = findHeaderIndex_(dh, ['ID Envío']);
    for (let r = detSh.getLastRow(); r >= 2; r--) {
      if (String(detSh.getRange(r, idx + 1).getValue()) === String(data.idEnvio)) detSh.deleteRow(r);
    }
    const eh = headerMap_(envSh);
    const filaEnv = findRowBy_(envSh,eh,['ID Envío'],data.idEnvio);
    if (filaEnv) envSh.deleteRow(filaEnv);
    auditorias.forEach(a => restaurarCamposInventarioEnvio_(a));
    auditorias.forEach(a => {
      const fila = findRowBy_(auditSh, headerMap_(auditSh), ['ID Operación'], a['ID Operación']);
      if (fila) marcarAuditoriaRevertida_(auditSh, fila, data.motivo);
    });
    actualizarEstadosInventario_(ss.getSheetByName(CFG.SHEETS.inventario));
    return 'Campaña ' + data.idEnvio + ' revertida: se retiraron ' + miembros.length +
      ' herramientas y la cabecera del envío. Auditoría conservada.';
  } finally { lock.releaseLock(); }
}

function revertirOperacionHerramienta(data) {
  validate_(data, ['idOperacion', 'motivo']);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = asegurarAuditoria_(), h = headerMap_(sh);
    const r = findRowBy_(sh, h, ['ID Operación'], data.idOperacion);
    if (!r) throw new Error('No se encontró la operación.');
    const row = sh.getRange(r,1,1,sh.getLastColumn()).getValues()[0];
    const campo = k => getCell_(row,h,[k]);
    if (norm_(campo('Estado')) !== 'aplicado') throw new Error('Esta operación ya está revertida.');
    const codigo = String(campo('Código')), instrumento = String(campo('Instrumento'));
    const tipo = norm_(campo('Acción'));
    const auditRows = readObjects_(sh);
    const pos = auditRows.findIndex(o => o['ID Operación'] === data.idOperacion);
    if (auditoriasPosteriores_(auditRows, pos, codigo, instrumento))
      throw new Error('Existe una operación posterior en esta herramienta. Revertí primero la más reciente.');
    const antes = JSON.parse(String(campo('Instantánea Anterior')));
    const despues = JSON.parse(String(campo('Instantánea Posterior')));
    const ss = getSpreadsheet_(), inv = ss.getSheetByName(CFG.SHEETS.inventario);

    if (tipo === 'envio') {
      const idEnvio = String(campo('ID Envío'));
      // Únicamente el detalle creado por ESTA operación, no toda la colección
      // de detalles de la herramienta: evita falsos positivos por otras campañas.
      const nuevos = despues.detalle.filter(d => !antes.detalle.some(a => a.key === d.key));
      if (nuevos.length !== 1) throw new Error('La operación no tiene un detalle único para revertir.');
      validarCampaniaSinMovimientos_(idEnvio,[{codigo,instrumento}]);
      const detalleSh = ss.getSheetByName(CFG.SHEETS.detalle);
      const fila = buscarFilaSnapshot_(detalleSh,'detalle',nuevos[0].key);
      if (!fila) throw new Error('No existe el detalle original de la incorporación.');
      const dh=headerMap_(detalleSh);
      if (String(getCellFromSheet_(detalleSh,fila,dh,['ID Envío'])) !== idEnvio ||
          identidadHerramienta_(getCellFromSheet_(detalleSh,fila,dh,['Código']),
              getCellFromSheet_(detalleSh,fila,dh,['Instrumento'])) !== identidadHerramienta_(codigo,instrumento))
        throw new Error('La identidad del detalle cambió. No se eliminó nada.');
      // Comprobar fechas programada/real antes de tocar registros.
      if (antes.inv && despues.inv) {
        const filaInv = buscarHerramientaUnica_(inv,codigo,instrumento);
        [24,25].forEach(j=>{
          if (!iguales_(antes.inv[j],despues.inv[j]) &&
              !iguales_(serializarValor_(inv.getRange(filaInv,j+1).getValue()),despues.inv[j]))
            throw new Error('Se modificó una fecha de la herramienta después de crear el envío. No se eliminó nada.');
        });
      }
      detalleSh.deleteRow(fila);
      restaurarCamposInventarioEnvio_(auditRows[pos]);
      recalcularGrupoEnvio_(idEnvio);
      actualizarEstadosInventario_(inv);
      marcarAuditoriaRevertida_(sh,r,data.motivo);
      return 'Herramienta ' + codigo + ' / ' + instrumento + ' quitada de la campaña ' +
        idEnvio + '. Se conservaron los registros de auditoría.';
    }

    // Las demás operaciones conservan las validaciones históricas anteriores.
    validarInstantanea_(codigo,instrumento,antes,despues);
    for (const tipoHoja of ['historial','certificados','detalle','intervalos']) {
      restaurarColeccion_(ss.getSheetByName(CFG.SHEETS[tipoHoja]),tipoHoja,antes[tipoHoja],despues[tipoHoja]);
    }
    const filaInv = (() => { try { return buscarHerramientaUnica_(inv,codigo,instrumento); } catch(e) { return null; } })();
    if (antes.inv) {
      const vals = antes.inv.map(deserializarValor_);
      if (filaInv) {
        for (let j=0;j<vals.length;j++) {
          if (!despues.inv || !iguales_(antes.inv[j],despues.inv[j]))
            inv.getRange(filaInv,j+1).setValue(vals[j]);
        }
      } else inv.getRange(inv.getLastRow()+1,1,1,vals.length).setValues([vals]);
    } else if (filaInv) inv.deleteRow(filaInv);
    actualizarEstadosInventario_(inv);
    marcarAuditoriaRevertida_(sh,r,data.motivo);
    return 'Operación revertida. Se restauraron fechas y registros anteriores. Los PDF físicos siguen conservados en Drive.';
  } finally { lock.releaseLock(); }
}

function enviarReporteMensualSiPendiente_() {
  const lock=LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const mes=Utilities.formatDate(new Date(),CFG.TZ,'yyyy-MM');
    const props=PropertiesService.getScriptProperties();
    const clave='AUTOSOL_REPORTE_MENSUAL_'+mes;
    if(props.getProperty(clave)==='ENVIADO')
      return 'El reporte mensual '+mes+' ya consta como enviado (control interno).';
    const hoja=getSpreadsheet_().getSheetByName(CFG.SHEETS.alertas);
    if(!hoja) throw new Error('Falta Registro de Alertas.');
    const enviado=readObjects_(hoja).some(r=>{
      const fecha=dateOut_(r['Fecha de Envío']);
      const tipo=norm_(r['Tipo de Alerta']);
      const obs=norm_(r['Observaciones']);
      return fecha.startsWith(mes) && norm_(r['Estado del Correo'])==='enviado' &&
        (tipo==='reporte mensual'||
         (obs.includes('reporte automatico')&&
          ['vencida','proxima a vencer'].includes(tipo)));
    });
    if(enviado){props.setProperty(clave,'ENVIADO');return 'El reporte mensual '+mes+' ya consta en Registro de Alertas.';}
    // El reporte se envía incluso si NO hay herramientas vencidas.
    const respuesta=enviarAlertas_({permitirVacio:true});
    props.setProperty(clave,'ENVIADO');
    return respuesta;
  }finally{lock.releaseLock();}
}

// Ejecutar manualmente si falló el reporte del mes.
function recuperarReporteMensual() {
  const resultado = enviarReporteMensualSiPendiente_();

  console.log(resultado);

  return resultado;
}

/* ============================================================
   AUTOSOL - Verificación preventiva para el traspaso de Calidad
   ============================================================ */
function diagnosticarAlertasAutosol(){
  const ui=SpreadsheetApp.getUi();
  const hoy=new Date();
  const anio=Number(Utilities.formatDate(hoy,CFG.TZ,'yyyy'));
  const mes=Number(Utilities.formatDate(hoy,CFG.TZ,'M'));
  const triggers=ScriptApp.getProjectTriggers().filter(t=>
    t.getHandlerFunction()==='verificarAlertasMensuales');
  const hallazgos=[];
  hallazgos.push('Disparadores diarios encontrados (propietario actual): '+triggers.length);
  if(triggers.length!==1)hallazgos.push('ATENCIÓN: debe existir exactamente uno.');
  try{
    const ss=getSpreadsheet_(), sh=ss.getSheetByName(CFG.SHEETS.inventario);
    validarEstructuraInventario_(sh);
    hallazgos.push('Inventario A:AF: correcto.');
    if(!ss.getSheetByName(CFG.SHEETS.alertas))throw new Error('Falta Registro de Alertas');
    hallazgos.push('Registro de Alertas: existe.');
    const d=getAppData();
    const activos=d.inventory.filter(t=>!isInactive_(t.activa)&&t.grupo&&String(t.grupo).toUpperCase()!=='E');
    hallazgos.push('Herramientas activas A-D: '+activos.length);
  }catch(e){hallazgos.push('ERROR DE DATOS: '+e.message);}
  hallazgos.push('Primer día de envío del mes actual (solo lunes a viernes): '+
    firstBusinessDay_(anio, mes-1)+'/'+mes+'/'+anio);
  hallazgos.push('Primer día de envío en enero próximo (solo lunes a viernes): '+
    firstBusinessDay_(anio+1, 0)+'/01/'+(anio+1));
  hallazgos.push('El envío se reintenta hasta el día 10 si falla, sin duplicar el correo.');
  hallazgos.push('Zona horaria configurada: '+CFG.TZ);
  hallazgos.push('La prueba NO mandó correos ni modificó registros.');
  const mensaje=hallazgos.join('\n\n');
  console.log(mensaje);
  ui.alert('Autosol | Diagnóstico de alertas',mensaje,ui.ButtonSet.OK);
  return mensaje;
}

function enviarPruebaReporteAutosol(){
  const correo=Session.getEffectiveUser().getEmail();
  if(!correo)throw new Error('No pude identificar tu correo para la prueba.');
  const data=getAppData(),hoy=startDay_(new Date());
  const activos=data.inventory.filter(t=>!isInactive_(t.activa)&&t.grupo&&String(t.grupo).toUpperCase()!=='E');
  const vencidas=activos.filter(t=>{const d=parseDate_(t.vencimiento);return d&&d<hoy;});
  const proximas=activos.filter(t=>{const d=parseDate_(t.vencimiento);return d&&d>=hoy&&daysBetween_(hoy,d)<=30;});
  const html=crearCorreoMensualBonito_(vencidas,proximas);
  enviarCorreoV4_(correo,'[PRUEBA - NO OPERATIVO] Autosol | Reporte mensual',
    'Prueba de envío sin registrar alertas. Vencidas: '+vencidas.length+
    '. Próximas a vencer: '+proximas.length,
    {htmlBody:'<p style="font-family:Arial;color:#b45309;font-weight:bold">PRUEBA TÉCNICA: no es el envío mensual oficial.</p>'+html});
  const mensaje='Se envió una PRUEBA únicamente a '+correo+
    '. No se registró como reporte mensual ni se envió a destinatarios operativos.';
  console.log(mensaje);
  SpreadsheetApp.getUi().alert(mensaje);
  return mensaje;
}

/**
 * AUTOSOL - Instalación de alertas de certificados
 * Ejecutar una vez en Jujuy y otra vez en Salta.
 */
function instalarAlertaCertificados30Dias() {
  habilitarAlertasV4_();
  const nombre = 'verificarCertificadosPendientes';

  const existentes = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === nombre);

  if (existentes.length > 0) {
    const mensaje =
      'La alerta de certificados ya tiene ' +
      existentes.length + ' disparador(es) instalado(s).';

    console.log(mensaje);
    return mensaje;
  }

  ScriptApp.newTrigger(nombre)
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .inTimezone(CFG.TZ)
    .create();

  const mensaje =
    'Alerta diaria de certificados instalada correctamente. ' +
    'Se ejecutará aproximadamente entre las 09:00 y 10:00.';

  console.log(mensaje);
  return mensaje;
}


/**
 * Diagnóstico: NO envía correos.
 */
function diagnosticarAlertaCertificados30Dias() {
  const nombre = 'verificarCertificadosPendientes';

  const triggers = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === nombre);

  const ss = getSpreadsheet_();

  const hojas = [
    CFG.SHEETS.envios,
    CFG.SHEETS.detalle,
    CFG.SHEETS.certificados,
    CFG.SHEETS.alertas
  ];

  const faltantes = hojas.filter(
    nombreHoja => !ss.getSheetByName(nombreHoja)
  );

  const resultado = {
    planilla: ss.getName(),
    idPlanilla: ss.getId(),
    disparadoresCertificados: triggers.length,
    hojasFaltantes: faltantes,
    destinatario: CFG.EMAIL_ALERTAS,
    copias: CFG.EMAIL_CC,
    estado: faltantes.length
      ? 'ERROR: Faltan hojas necesarias'
      : triggers.length
        ? 'Disparador instalado'
        : 'SIN DISPARADOR: Hay que instalarlo'
  };

  console.log(JSON.stringify(resultado, null, 2));

  return resultado;
}

/**
 * AUTOSOL - Alerta de certificados pendientes
 *
 * - Solo lunes a viernes.
 * - No considera feriados.
 * - Evita ejecuciones simultáneas.
 * - Mantiene el control de alertas ya enviadas
 *   de la función original.
 */
function verificarCertificadosPendientes() {

  const fechaLocal = Utilities.formatDate(
    new Date(),
    CFG.TZ,
    'yyyy-MM-dd'
  );

  const [anio, mes, dia] = fechaLocal
    .split('-')
    .map(Number);

  const diaSemana = new Date(
    Date.UTC(anio, mes - 1, dia)
  ).getUTCDay();

  // Domingo = 0, sábado = 6.
  if (diaSemana === 0 || diaSemana === 6) {
    const mensaje =
      'Hoy es fin de semana. ' +
      'La alerta de certificados no se envía.';

    console.log(mensaje);
    return mensaje;
  }

  // Evita que dos ejecuciones simultáneas
  // consulten y envíen la misma alerta.
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    throw new Error(
      'No se pudo obtener el bloqueo de alertas. ' +
      'Se intentará en la próxima ejecución.'
    );
  }

  try {
    return verificarCertificadosPendientesCore_();
  } finally {
    lock.releaseLock();
  }
}
