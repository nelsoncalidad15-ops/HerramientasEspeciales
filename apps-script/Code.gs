// Generado por scripts/build_web.py. Pegar como único Code.gs en Apps Script.

// ----- Code.gs -----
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

// doGet/doPost están en Api.gs. La interfaz se publica fuera de Apps Script.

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


// ----- KitBase.gs -----
const KIT_V4_HEADERS_ = ["ID referencia", "Código VW", "POC oficial", "Descripción", "Nivel de kit", "Proveedor", "Opción mercado", "Calibración base", "Plazo base", "Criterio PDF", "Fuente / revisión", "Estado referencia", "Estado disponibilidad", "Declaración inicial", "Código disponible", "POC disponible", "Ubicación", "N.º controles vinculados", "Observaciones", "Actualizado", "Usuario", "Revisión local", "Control sugerido (no confirmado)", "Cruce documental inicial"];
const KIT_V4_SEED_ = {"Salta":[["VW26-001","3036","V03839300BR","CONTRASOPORTE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3036","V03839300BR","2-A-1","","","","","","","—"],["VW26-002","3093","V03839300EC","PINZAS PARA TUBOS FLEXIBLES DE HASTA 40MM","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3093","V03839300EC","1-2-D","","","","","","","—"],["VW26-003","3094","V03839300A","PINZAS ESTRANGULADORAS PARA TUBOSFLEXIBLES HASTA Ø25MM","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3094","V03839300A","2-C-1","","","","","","","—"],["VW26-004","3217","V03839303L","LLAVE TUERCA CONJUNTO A FORADO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3217","V03839303L","2-A-2","","","","","","","—"],["VW26-005","3220","V03839303N","LLAVE ARTICULADA","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3220","V03839303N","4-3-C02","","","","","","","—"],["VW26-006","3359","V03839306CG","ÚTIL BLOQUEO POLEA ÁRBOL DE LEVAS Y BIPOLEA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3359","V03839306CG","1-2-C","","","","","","","—"],["VW26-007","3371","V04025024CA","CALIBRE DE AJUSTE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3371","V04025024CA","2-C-1","","","","","","","—"],["VW26-008","3392","V03839306ED","ALICATE DESENCAJAR REVESTIMIENTO PUERTA","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3392","V03839306ED","2-E-2","","","","","","","—"],["VW26-009","3409","V03839037BG","REMOVEDOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3409","V03839037BG","4-2-B02","","","","","","","—"],["VW26-010","3415","V03839300G","SUJETAR POLEAS Y PIÑONES","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3415","V03839300G","2-A-1","","","","","","","—"],["VW26-011","3417","V03839306ER","EXTRACTOR DE FILTRO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3417","V03839306ER","2-D-1","","","","","","","—"],["VW26-012","80-200","V03839111FP","PALANCA SOLTAR GRAPAS GUARNECIDO","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","80-200","V03839111FP","5-3-C01","","","","","","","—"],["VW26-013","10-222B","V03839310LR","SUJETA MOTOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222B","V03839310LR","SALA HHEE","","","","","","","—"],["VW26-014","10-222A/10","V03839037AQ","GANCHO","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/10","V03839037AQ","5-4-D01","","","","","","","—"],["VW26-015","10 -222A/12","V03839037AR","GRILLETE","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10 -222A/12","V03839037AR","2-C-2","","","","","","","—"],["VW26-016","10 -222/16A","V03839200CE","ADAPTADOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10 -222/16A","V03839200CE","T (TALLER)","","","","","","","—"],["VW26-017","10-222A/18","V03839111HN","ADAPTADOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/18","V03839111HN","6-3-C02","","","","","","","—"],["VW26-018","10-222A/20","V03839111FD","ADAPTADORES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/20","V03839111FD","2-C-2","","","","","","","—"],["VW26-019","10-222A/29","V03839111CA","ADAPTADORES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/29","V03839111CA","6-4-D02","","","","","","","—"],["VW26-020","2024B","V03839310LS","DESPLAZAR COLGADO EL GRUPO MOTOPROPULSOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2024B","V03839310LS","5-5-E01","","","","","","","—"],["VW26-021","3190A","V03839300EM","MANDRIL DE CENTRAJE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3190A","V03839300EM","2-B-2","","","","","","","—"],["VW26-022","3287A","V03839300S","EXTRACTOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3287A","V03839300S","2-C-2","","","","","","","—"],["VW26-023","VAG 1345A","ASE40120101000","MEDIDOR DE PRESIÓN DE ACEITE","Básico Avanzado Experto","VWAG","X","No","","Sí – 36 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAG 1342","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. PDF identifica VAG 1342; verificar versión de base 1345A.","","","","21 · AS-MB09","Sí – VAG 1342 vigente"],["VW26-024","VAS 6762/45","ASE44711400000","PUNTA DE PRUEBA","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6762/45","ASE44711400000","2-E-1 VAG6839","","","","","","","—"],["VW26-025","VAS 6150G","ASE99520676059","Equipos de diagnóstico (ESPAÑOL)","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6150F; indica 6150E","","","","","Tiene 6150E, pidió F; base exige G. Confirmar versión admitida.","","","","","—"],["VW26-026","VAS 6154B","ASE40543103000","Cabezal de equipo de diagnostico (módulo wifi)","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6154B","ASE40543103000","T (TALLER)","","","","","","","—"],["VW26-027","VAG 1752/1","ASE40600200000","COMPRESOR DE ESPIRALES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1752/1","ASE40600200000","4-4-D03","","","","","","","—"],["VW26-028","VAG 1752/5","ASE40600600000","PATILLA DE SUJECIÓN DE ESPIRALES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1752/5","ASE40600600000","4-4-D03","","","","","","","—"],["VW26-029","VAG 1752/7","ASE40601500000","PINZAS PARA ESPIRALES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1752/7","ASE40601500000","4-4-D03","","","","","","","—"],["VW26-030","VAS 6622A","ASE41716501000","RECOLECTOR DE ACEITE","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6622A","ASE41716501000","T (TALLER)","","","","","","","—"],["VW26-031","VAS 761 003","ASE76100300000","Equipo de carga y purga de frenos","Básico Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 4: 5234","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí: VAS 5234/6860","","","","","La base permite VAS 5234 o VAS 6860. La base permite VAS 5234 o VAS 6860. Base admite VAS 5234/6860; PDF 36 meses para ambos.","","","","28 · AS-EPF01-A; 29 · AS-EPF01-F","Sí – VAS 5234 vigente"],["VW26-032","VAG 1332A","ASE44027101000","TORQUIMETRO 40-200 NM","Básico Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 4","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332A","ASE44027101000","2-B-2","","Verificar certificado y fecha real (archivo 1111.pdf).","","","","5 · TOR-01","Sí – TOR-01 vigente"],["VW26-033","VAS GRX / VAS 6161A + cargador de baterías","VAS GRX 3000 / ASE44704201000 (VAS 6161A) + cargador de baterías","Estación de diagnóstico, carga, recuperación y ensayo de baterías / Comprobador + cargador de batería","Básico Avanzado Experto","Midtronics Argentina / VWAG","X","Sí","36 meses","No expreso; kit marca Sí","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS GRX / VAS 6161 + cargador de baterías","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. Base indica HHEE a calibrar; PDF no menciona código expresamente. Confirmar alcance.","","","","","No figura"],["VW26-034","3122C","V04025027ND","Llave saca bujia","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: 3122B","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW.","","","","","—"],["VW26-035","VAS 895015","ASE89501500000","Espatulas tablero","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 895015","ASE89501500000","4-1-A03","","","","","","","—"],["VW26-036","T10538","V03839124PM","Extractor difusores centrales","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10538","V03839124PM","6-2-B02","","","","","","","—"],["VW26-037","T10236","V03839124HK","Saca clip plancha de abordo","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10236","V03839124HK","6-2-B01","","","","","","","—"],["VW26-038","T10518A","V03839310FL","Saca clip manijon de techo","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10518A","V03839310FL","4-2-B02","","","","","","","—"],["VW26-039","T40233","V03839111GD","Espatula tapizado de techo","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40233","V03839111GD","6-3-C01","","","","","","","—"],["VW26-040","T40280","V03839111GA","Saca clip pilar \"A\"","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40280","V03839111GA","2-C-2","","","","","","","—"],["VW26-041","VAS 761 001","ASE76100100000","Ki Herramientas para pastillas de frenos","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 761 001","ASE76100100000","1-3-D01","","","","","","","—"],["VW26-042","T10014","V03839037FS","Soporte T10014","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10014","V03839037FS","2-E-2","","","","","","","—"],["VW26-043","T10022","V03839037RL","COLOCADOR BOMBA DE ACEITE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10022","V03839037RL","2-C-2","","","","","","","—"],["VW26-044","T10027A","V03839124BF","PASADOR GALGA PALANCA DE CAMBIO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10027A","V03839124BF","1-2-C","","","","","","","—"],["VW26-045","T10050","V03839037DA","Posicionador del cigüeñal T10050","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10050","V03839037DA","1-3-C01","","","","","","","—"],["VW26-046","T10051A","V03839310LJ","LLAVE RETENER POLEA EQUILIBRADA DE ÁRBOL LEVAS","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10051A","V03839310LJ","2-A-1","","","","","","","—"],["VW26-047","T10052","V03839124BH","EXTRACTOR POLEA EQUILIBRADA ÁRBOL LEVAS","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10052","V03839124BH","1-3-C02","","","","","","","—"],["VW26-048","T10057","V03839037EA","EXTRACTOR DE RADIO NAVEGADOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10057","V03839037EA","2-E-2","","","","","","","—"],["VW26-049","T10060A","V03839037LK","Traba tensor PoliV","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10060A","V03839037LK","1-2-C","","","","","","","—"],["VW26-050","T10118","V03839037RC","Desmontar sensor de presión de combustible","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10118","V03839037RC","2-E-2","","","","","","","—"],["VW26-051","T10145","V03839037DH","EMPUJADOR PISTÓN PINZA DE FRENO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10145","V03839037DH","2-D-1","","","","","","","—"],["VW26-052","T10165","V03839124GG","COMPRESOR DE PISTON DE FRENO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10165","V03839124GG","1-3-C02","","","","","","","—"],["VW26-053","T10170A","V03839124GE","PUESTA A PUNTO DEL CIGÜEÑAL","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10170A","V03839124GE","1-2-C","","","","","","","—"],["VW26-054","T10172B","V04025025RT","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T10172B","V03839310QC","2-A-1 T10172A","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-055","T10202","V03839037QH","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10202","V03839037QH","6-1-A03","","","","","","","—"],["VW26-056","T10265","V03839037AE","PALANCA PARA LA RETENCIÓN DEL RODILLO TENSOR DE LA CORREA DE DISTRIBUCIÓN","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10265","V03839037AE","1-2-C","","","","","","","—"],["VW26-057","T10340","V03839124AQ","PERNO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10340","V03839124AQ","5-2-B01","","","","","","","—"],["VW26-058","T10370","V03839124HD","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10370","V03839124HD","6-3-C01","","","","","","","—"],["VW26-059","T10383","V03839124ML","CUÑAS","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10383","V03839124ML","2-C-2","","","","","","","—"],["VW26-060","T10385","V03839037FC","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10385","V03839037FC","6-2-B03","","","","","","","—"],["VW26-061","T10389","V03839037RJ","ÚTIL DE MONTAJE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10389","V03839037RJ","2-E-2","","","","","","","—"],["VW26-062","T10405","V03839037BP","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10405","V03839037BP","6-3-C01","","","","","","","—"],["VW26-063","T10468","V03839037FM","PLANCHA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10468","V03839037FM","6-2-B02","","","","","","","—"],["VW26-064","T10475","V03839037GQ","Herramienta de retención","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10475","V03839037GQ","2-A-1","","","","","","","—"],["VW26-065","T10476A","V03839310EC","Herramienta de montaje","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10476A","V03839310EC","6-2-B03","","","","","","","—"],["VW26-066","T10477","V03839037GD","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10477","V03839037GD","6-2-B02","","","","","","","—"],["VW26-067","T10478B","V03839037GA","Dispositivo desmontaje","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10478B","V03839037GA","6-2-B03","","","","","","","—"],["VW26-068","T10487","V04025027PR","ÚTIL DE PRESIÓN","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T10487","V03839037LB","6-2-B01","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-069","T10494","V03839037KD","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10494","V03839037KD","4-3-C02","","","","","","","—"],["VW26-070","T10499A","V03839310GL","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10499A","V03839310GL","6-1-A01","","","","","","","—"],["VW26-071","T10500","V03839037JT","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10500","V03839037JT","6-1-A01","","","","","","","—"],["VW26-072","T10530","V03839124PC","Extractor de bobina motor 1.6 MSI/UP","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10530","V03839124PC","1-2-C","","","","","","","—"],["VW26-073","T40011","V03839111AP","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40011","V03839111AP","6-1-A02","","","","","","","—"],["VW26-074","T40055","V03839141E","EXTRACTOR DE LINEAS DE COMBUSTIBLE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40055","V03839141E","2-A-2","","","","","","","—"],["VW26-075","T40091A","V03839142DF","SOPORTE MOTOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40091A","V03839142DF","4-5-E01","","","","","","","—"],["VW26-076","T40093C","V03839141TC","ACCESORIO PARA SOPORTE MOTOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40093C","V03839141TC","6-5-E01","","","","","","","—"],["VW26-077","BRT02023","BR T02 023","Plantilla parabrisas Amarok","Básico Avanzado Experto","VWB","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (observación: se pedirá)","BRT02023","BR T02 023","SE PEDIRA","","El kit dice Sí, pero ubicación dice SE PEDIRÁ. Confirmar disponibilidad.","","","","","—"],["VW26-078","T10549","V03839310DP","Extractor tapon de carter motor 2.0 nueva generacion","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10549","V03839310DP","6-2-B03","","","","","","","—"],["VW26-079","VAS 852 015","ASE85201500000","Juego de cuña de plástico","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","No figura","No figura","","","","","No figura en el kit de Salta. Confirmar existencia.","","","","","—"],["VW26-080","VAS 6343","ASE46973100000","Calibre para medición de discos de freno","Básico Avanzado Experto","VWAG","","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","No figura","No figura","","","","","No figura en el kit de Salta. Confirmar existencia. No figura en el kit de Salta. Confirmar existencia. Jujuy declara tenerla. No figura en el kit ni en registro de Salta.","","","","","No figura"],["VW26-081","VAS 6262A","ASE40134601000","Adaptador para llenado de aceite","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262A","ASE40134601000","4-1-A03","","","","","","","—"],["VW26-082","2003","V03839200N","Anillo","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2003","V03839200N","1-3-C02","","","","","","","—"],["VW26-083","2010","V03839200A","ÚTIL DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2010","V03839200A","2-B-2","","","","","","","—"],["VW26-084","2036","V03839111AJ","COLOCADOR DE VÁLVULAS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2036","V03839111AJ","2-E-2","","","","","","","—"],["VW26-085","3002","V03839200L","ÚTIL DE PRESIÓN PARA EL DESMONTAJE LOS PIÑONES DE LA CAJA DE CAMBIOS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3002","V03839200L","1-2-D","","","","","","","—"],["VW26-086","3067","V03839300BS","SUJETAR VOLANTE MOTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3067","V03839300BS","1-2-D","","","","","","","—"],["VW26-087","3070","V03839300CL","Perno guía 3070","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3070","V03839300CL","5-3-C01","","","","","","","—"],["VW26-088","3083","V04025024BP","EXTRACTOR DE SELLOS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","3083","V03839140N","2-C-2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-089","3203","V03839140K","EXTRACTOR ANILLO RETEN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3203","V03839140K","2-A-2","","","","","","","—"],["VW26-090","3301","V03839300AF","CASQUILLO/EMPUJADOR CON TORNILLO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3301","V03839300AF","2-B-2","","","","","","","—"],["VW26-091","3310","V03839306AT","EMBOCADURA LLAVE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3310","V03839306AT","2-B-2","","","","","","","—"],["VW26-092","3320","V03839306AM","LLAVE PARA REGLAJE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3320","V03839306AM","2-A-2","","","","","","","—"],["VW26-093","3337","V03839306BN","JUEGO DE LLAVES PARA SONDAS LAMBDA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3337","V03839306BN","1-2-E","","","","","","","—"],["VW26-094","3346","V03839300T","Útil de montaje","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3346","V03839300T","1-3-B03","","","","","","","—"],["VW26-095","3356","V03839306CN","RODILLO DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3356","V03839306CN","2-E-2","","","","","","","—"],["VW26-096","3364","V03839306CQ","EXTRACTOR DE SELLOS DE VÁSTAGO DE VÁLVULA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3364","V03839306CQ","1-3-B03","","","","","","","—"],["VW26-097","3365","V03839306CR","COLOCADOR DE SELLOS DE VÁSTAGO DE VÁLVULAS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3365","V03839306CR","2-D-2","","","","","","","—"],["VW26-098","3399","V03839306EE","ÚTIL DE MONTAJE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3399","V03839306EE","2-C-2","","","","","","","—"],["VW26-099","3400","V03839306DB","LLAVE PARA POLEA ALTERNADOR DE GIRO LIBRE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3400","V03839306DB","1-2-D","","","","","","","—"],["VW26-100","3410","V03839306EP","LLAVE PARA TORNILLOS DE BALANCINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3410","V03839306EP","1-3-B01","","","","","","","—"],["VW26-101","3424","V03839306FJ","Esparcidor","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3424","V03839306FJ","5-3-C01","","","","","","","—"],["VW26-102","3456","V04025024CM","Útil de presión","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","3456","V03839306AG","2-D-2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-103","40-21","V03839111KD","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","40-21","V03839111KD","2-B-1","","","","","","","—"],["VW26-104","30-100","V03839111JL","Casquillo de embutición","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-100","V03839111JL","1-3-B02","","","","","","","—"],["VW26-105","30-555","V03839900TN","Herramienta de presion","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-555","V03839900TN","1-2-D","","","","","","","—"],["VW26-106","40-204A","V03839111KL","Mordaza","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","40-204A","V03839111KL","2-A-2","","","","","","","—"],["VW26-107","VAG 1763B","ASE40143002000","MED. COMPRESIÓN NAFTADIES","Avanzado Experto","VWAG","","Sí","36 meses (1763)","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Pedida","Pedida: VAG 1763","","","","","Falla/baja. Confirmar recepción del POC 4795681 y calibración. Falla/baja. Confirmar recepción del POC 4795681 y calibración. Confirmar recepción del POC y calibración.","","","","19 · AS-MB07 (baja)","Baja – AS-MB07"],["VW26-108","VAS 6122","ASE40451200000","JUEGO DE TAPONES DE CIERRE PARA MOTORES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6122","ASE40451200000","2-E-2","","","","","","","—"],["VW26-109","VAS 6394A","ASE40456001000","Tester alta presion","Avanzado Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6394","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. Verificar fecha real: certificado 2141-09-22 vs registro 09/10/2024.","","","","26 · AS-MB14","Sí – vigente"],["VW26-110","VAS 6684","ASE40463100000","Equipo de medición de cantidades en retorno VAS 6684","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6684","ASE40463100000","1-1-C","","","","","","","—"],["VW26-111","VAS 5256","ASE40900600000","ADAPTADOR 2 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5256","ASE40900600000","2-E-1","","","","","","","—"],["VW26-112","VAS 5257","ASE40900800000","ADAPTADOR 3 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5257","ASE40900800000","2-E-1","","","","","","","—"],["VW26-113","VAS 5258A","ASE40900901000","ADAPTADOR 4 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5258A","ASE40900901000","2-E-1 VAS5258","","","","","","","—"],["VW26-114","VAS 5261","ASE40901200000","ADAPTADOR 5 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5261","ASE40901200000","2-E-1","","","","","","","—"],["VW26-115","VAS 5565","ASE40901400000","Adaptador para módulo de medición / osciloscopio digital con memoria DSO (5 polos) VAS 5565","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5565","ASE40901400000","2-E-1","","","","","","","—"],["VW26-116","VAS 6380B","Boletín Informativo WS 001_22 - Equipamiento de taller (ASE41006002000)","Estación de A/A","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 8 (peso)","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6380B","Boletín Informativo WS 001_22 - Equipamiento de taller (ASE41006002000)","T (TALLER) VAS 6415","","Registro vencido: confirmar calibración.","","","","53 · EAA-01 (equivalencia pendiente)","Sí – VAS 6415 vencida (E)"],["VW26-117","VAS 6127A","ASE41011201000","Maletín útiles de desbloqueo VAS 6127A","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6127A","ASE41011201000","1-1-B VAS6127","","","","","","","—"],["VW26-118","VAS 6201A (Discontinuado) Adquirir equivalente en mercado","ASE41835001000 (Discontinuado) Sólo equivalente en mercado","BUSCAFUGAS DE AIRE ACONDICIONADO","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6201A","","","","","Base indica discontinuado y equivalente de mercado. Conservar si operativo.","","","","","—"],["VW26-119","VAG 1332/6","ASE44027300000","ACC. DE TORQUIMETRO VAS 1332","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332/6","ASE44027300000","1-2-C","","","","","","","—"],["VW26-120","VAG 1634B","ASE45145502000","ALICATE PARA GANCHOS DE TAPICERÍA","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1634B","ASE45145502000","4-2-B03","","","","","","","—"],["VW26-121","VAS 1682A","ASE45147201000","Tenazas","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 1682A","ASE45147201000","2-D-2","","","","","","","—"],["VW26-122","VAG 1332/11","ASE46556000000","TAQUÍMETRO MEDIANO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332/11","ASE46556000000","1-2-C","","","","","","","—"],["VW26-123","VAG 1785","ASE47200600000","Kit de adaptadores para circuito frigorífico V.A.G 1785/110 R134a.","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1785","ASE47200600000","2-C-2","","","","","","","—"],["VW26-124","T10001","V03839037BE","Kit para montar/desmontar cazoleta/amortiguador","Avanzado Experto","V03839037BE","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10001","V03839037BE","1-1-B","","","","","","","—"],["VW26-125","T10005","V03839037QS","TENAZA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10005","V03839037QS","2-B-2","","","","","","","—"],["VW26-126","T10030","V03839037RM","ÚTIL COLOCAR COJINETE METALGOMA DEL GRUPO FINAL","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10030","V03839037RM","4-3-C01","","","","","","","—"],["VW26-127","T10039","V03839037DS","SEPARAR REVESTIMIENTO DEL TECHO SOLAR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10039","V03839037DS","2-D-2","","","","","","","—"],["VW26-128","T10053","V03839037CK","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10053","V03839037CK","2-C-2","","","","","","","—"],["VW26-129","T10058","V03839037HE","ADAPTADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10058","V03839037HE","6-3-C01","","","","","","","—"],["VW26-130","T10064","V03839037RN","DISPOSITIVO MONTAJE RODAMIENTO RUEDA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10064","V03839037RN","2-B-1","","","","","","","—"],["VW26-131","T10079","V03839124DS","PERNO GUÍA ACCIONAMIENTO (02T)","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10079","V03839124DS","1-2-C","","","","","","","—"],["VW26-132","T10080","V03839037MG","ÚTIL COLOCAR LOS EJES EN LA PLACA DE COJINETES (02T)","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10080","V03839037MG","2-C-1","","","","","","","—"],["VW26-133","T10081","V03839037MH","ÚTIL SEPARAR LOS EJES DE LA PLACA DE COJINETES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10081","V03839037MH","2-C-1","","","","","","","—"],["VW26-134","T10082","V04025028NR","INSTALADOR DE RETÉN DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T10082","V03839037MJ","2-A-2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-135","T10083","V03839124EA","BASE COLOCAR LOS EJES EN LA PLACA DE COJINETES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10083","V03839124EA","5-3-C01","","","","","","","—"],["VW26-136","T10084A","V03839124EB","BASE SEPARAR LOS EJES DE LA PLACA DE COJINETES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10084A","V03839124EB","2-C-1","","","","","","","—"],["VW26-137","T10085","V03839037MK","ÚTIL SEPARAR LOS EJES Y PLACA DE COJINETES DE CARCASA CAM.","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10085","V03839037MK","2-B-2","","","","","","","—"],["VW26-138","T10108","V03839124AS","SOPORTE CAJA DE CAMBIOS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10108","V03839124AS","5-5-E02","","","","","","","—"],["VW26-139","T10133/19","V03839037KE","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10133/19","V03839037KE","5-2-B01","","","","","","","—"],["VW26-140","T10133C","V03839124FD","SET DE HERRAMIENTAS PARA EXTRACCIÓN DE INYECTORES DE FSI","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10133C","V03839124FD","1-3-E02","","","","","","","—"],["VW26-141","T10134","V03839037RR","DISPOSITIVO DE MONTAJE DE RETEN Y DE RUEDA, GENERATRIZ EN CIGÜEÑAL","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10134","V03839037RR","1-3-C03","","","","","","","—"],["VW26-142","T10159B","V03839310DN","Herramienta de liberación","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10159B","V03839310DN","6-2-B01","","","","","","","—"],["VW26-143","T10162A","V03839124FT","Tubo masa de rueda trasera","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10162A","V03839124FT","2-D-2 T10162","","","","","","","—"],["VW26-144","T10187","V03839037EC","Extractor de rotulas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10187","V03839037EC","6-1-A02","","","","","","","—"],["VW26-145","T10238","V03839124HL","ÚTIL PARA DESBLOQUEAR MÓDULO DEL PEDAL DE ACELERADOR (GUÍA IZQUIERDA)","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10238","V03839124HL","2-A-2","","","","","","","—"],["VW26-146","T10249","V03839037H","HERRAMIENTA DE BLOQUEO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10249","V03839037H","4-2-B02","","","","","","","—"],["VW26-147","T10354","V03839037PH","PRESIONADOR DE SELLOS DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10354","V03839037PH","2-A-2","","","","","","","—"],["VW26-148","T10355A","V03839124QF","CONTRASOPORTE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10355A","V03839124QF","2-A-1","","","","","","","—"],["VW26-149","T10364A","V03839310PB","INSERTO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10364A","V03839310PB","2-D-1","","","","","","","—"],["VW26-150","T10377","V03839124KH","COLOCADOR DE O'RINGS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10377","V03839124KH","2-D-2","","","","","","","—"],["VW26-151","T10382","V03839037JL","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10382","V03839037JL","2-D-1","","","","","","","—"],["VW26-152","T10384","V03839037LF","ADAPTADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10384","V03839037LF","6-1-A02","","","","","","","—"],["VW26-153","T10395B","V03839310EF","JUEGO DE LLAVES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10395B","V03839310EF","5-1-A02","","","","","","","—"],["VW26-154","T10456","V03839037TA","LLAVE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10456","V03839037TA","6-3-C01","","","","","","","—"],["VW26-155","T10465","V03839037FK","EXTRACTOR CONECTOR MECATRÓNICA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10465","V03839037FK","1-2-D","","","","","","","—"],["VW26-156","T10479B","V03839310PC","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10479B","V03839310PC","5-3-C01","","","","","","","—"],["VW26-157","T10485A","V03839310PF","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10485A","V03839310PF","6-2-B03","","","","","","","—"],["VW26-158","T10486A","V03839037HB","Centradores","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10486A","V03839037HB","6-2-B03","","","","","","","—"],["VW26-159","T10497B","V03839142AL","SOPORTE DE TRANSMISIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10497B","V03839142AL","5-2-B03","","","","","","","—"],["VW26-160","T10508","V03839037LG","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10508","V03839037LG","6-1-A02","","","","","","","—"],["VW26-161","T10520A","V03839310GG","EXTRACTOR PARA SEPARAR JUNTA HOMOCINÉTICA DE BUJE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10520A","V03839310GG","1-3-B01","","","","","","","—"],["VW26-162","T10527","V03839124PB","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10527","V03839124PB","6-3-C01","","","","","","","—"],["VW26-163","T20143","V03839202B","GANCHOS EXTRACTORES DE SELLOS DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T20143","V03839202B","2-C-2","","","","","","","—"],["VW26-164","T40008","V04025025SG","ÚTIL COLOCAR RETEN. PIEZA DE PRESION.","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T40008","V03839111KS","2-E-2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-165","T40064","V03839141BC","UTIL DE EXTRACCIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40064","V03839141BC","2-D-1","","","","","","","—"],["VW26-166","T40175","V03839141AD","EXTRACTOR / COLOCADOR DE BOMBA DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40175","V03839141AD","1-3-C01","","","","","","","—"],["VW26-167","T40265","V03839111EL","TRABA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40265","V03839111EL","6-2-B01","","","","","","","—"],["VW26-168","VW207C","V03839140BE","Punzón VW 207 C","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW207C","V03839140BE","2-A-2","","","","","","","—"],["VW26-169","VW222A","V03839140BF","CENTRADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW222A","V03839140BF","6-2-B01","","","","","","","—"],["VW26-170","VW401A","V03839310NH","PLACA DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW401A","V03839310NH","5-2-B01","","","","","","","—"],["VW26-171","VW402A","V03839310NJ","PLACA DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW402A","V03839310NJ","5-2-B01","","","","","","","—"],["VW26-172","VW407","V03839140DP","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW407","V03839140DP","2-D-2","","","","","","","—"],["VW26-173","VW408A","V03839140DQ","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW408A","V03839140DQ","2-D-2","","","","","","","—"],["VW26-174","VW412","V03839140DT","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW412","V03839140DT","1-3-C02","","","","","","","—"],["VW26-175","VW415A","V03839140EA","TUBO DE PRESIÓN PARA DSG","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW415A","V03839140EA","2-D-2","","","","","","","—"],["VW26-176","VW422","V03839140EK","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW422","V03839140EK","5-2-B02","","","","","","","—"],["VW26-177","VW432","V03839140EP","ÚTIL DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW432","V03839140EP","5-2-B02","","","","","","","—"],["VW26-178","VW433","V03839140EQ","PIEZA DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW433","V03839140EQ","2-A-2","","","","","","","—"],["VW26-179","VW522","V03839140FR","CASQUILLO DE APOYO PARA TREN DELANTERO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW522","V03839140FR","1-2-C","","","","","","","—"],["VW26-180","VW541/1A","V03839140GA","PALANCA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW541/1A","V03839140GA","2-E-2","","","","","","","—"],["VW26-181","VW541/5","V03839140GB","LEVA PALANCA VÁLVULAS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW541/5","V03839140GB","2-E-2","","","","","","","—"],["VW26-182","VW681","V03839140GL","Palanca para desencajar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW681","V03839140GL","2-C-2","","","","","","","—"],["VW26-183","VW771","V03839140JF","EXTRACTOR MULTIPROPÓSITO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW771","V03839140JF","1-3-F03","","","","","","","—"],["VW26-184","3033","V03839200C","UTIL DE ENGANCHE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3033","V03839200C","T (TALLER)","","","","","","","—"],["VW26-185","VAS 6213","ASE40310000000","BOMBA MANUAL DE VACIO","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6213","ASE40310000000","1-3-D01","","Registrado y vigente.","","","","12 · AS-BV01","Sí – vigente"],["VW26-186","VAS 6931A","ASE40610901000","ELEVADOR DE MOTORES Y CAJAS","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6931A","ASE40610901000","T (TALLER)","","","","","","","—"],["VW26-187","VAS 6100","ASE45600200000","Grúa de taller VAS 6100","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6100","ASE45600200000","T (TALLER)","","","","","","","—"],["VW26-188","VAS 6095A","ASE45600401000","SOPORTE MOTOR","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6095A","ASE45600401000","T (TALLER)","","","","","","","—"],["VW26-189","BALANZA","BALANZA","BALANZA DIGITAL","Avanzado Experto","NACIONAL","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","BALANZA","BALANZA","5-4-D02","","","","","","","—"],["VW26-190","VAS 6654","ASE40616800000","Prensa Hidrulica","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6654","ASE40616800000","T (TALLER)","","Está en kit, no en registro. Solicitar certificado/calibración.","","","","","No figura"],["VW26-191","T40270","V03839111ES","Extraccion tornillos tapa de cilindro","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40270","V03839111ES","1-3-B01","","","","","","","—"],["VW26-192","VAS 6964","ASE48555900000","PRENSA AROS DE PISTÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6964","ASE48555900000","4-2-B02","","","","","","","—"],["VW26-193","VAS 6262/2","ASE40135100000","Adaptador llenado aceite","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/2","ASE40135100000","4-1-A03","","","","","","","—"],["VW26-194","T40098","V03839141BL","Correa Poly V: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40098","V03839141BL","6-3-C01","","","","","","","—"],["VW26-195","T40087","V03839141G","Correa Poly V: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40087","V03839141G","1-3-B01","","","","","","","—"],["VW26-196","T40298A","V04025022RJ","Polea Cigüeñal: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40298A","V04025022RJ","6-4-D01","","","","","","","—"],["VW26-197","T40384","V03839141ND","Polea Cigüeñal: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40384","V03839141ND","5-2-B03","","","","","","","—"],["VW26-198","T40019","V03839141AS","Reten del cigüeñal lado polea: sustituir","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40019","V03839141AS","5-2-B02","","","","","","","—"],["VW26-199","T40320B","V03839142AB","Reten del cigüeñal lado polea: sustituir","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40320B","V03839142AB","1-3-C01","","","","","","","—"],["VW26-200","10-201","V03839111GS","Disco de arrastre: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-201","V03839111GS","5-2-B02","","","","","","","—"],["VW26-201","T10122C","V03839310HQ","Reten del cigüeñal lado cambio: sustituir","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10122C","V03839310HQ","6-4-D03","","","","","","","—"],["VW26-202","T10473","V03839124NF","Rueda generatriz: comprobar Tarjeta para verificar pista de rueda generatriz cigüeñal","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10473","V03839124NF","1-3-C01","","","","","","","—"],["VW26-203","VW382","V03839140BQ","Pistones: medicion voladizo PMS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW382","V03839140BQ","1-3-CO1","","","","","","","—"],["VW26-204","VW385/17","V03839140AB","Pistones: medicion voladizo PMS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW385/17","V03839140AB","1-3-C01","","","","","","","—"],["VW26-205","VAS 6071","ASE46971100000","MICRÓMETRO","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6071","ASE46971100000","4-3-C02","","Está en kit, no en registro. Solicitar certificado/calibración.","","","","","No figura"],["VW26-206","T10361A","V03839124PA","Retenes para unidades inyectoras: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10361A","V03839124PA","6-2-B03","","","","","","","—"],["VW26-207","T40245","V03839111CN","Cadena de accionamiento para bomba de alta presion","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40245","V03839111CN","1-3-B01","","","","","","","—"],["VW26-208","3212","V03839303J","Bomba liquido refrigerante: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3212","V03839303J","2-A-2","","","","","","","—"],["VW26-209","VAS 6208","ASE45601500000","Bandeja recolectora de liquidos","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6208","ASE45601500000","T (TALLER)","","","","","","","—"],["VW26-210","T40292","V03839111SG","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40292","V03839111SG","2-A-1","","","","","","","—"],["VW26-211","VAS 251 401","ASE25140100000","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 401","ASE25140100000","4-2-B03","","","","","","","—"],["VW26-212","VAS 251 409","ASE25140900000","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 409","ASE25140900000","4-2-B03","","","","","","","—"],["VW26-213","VAS 251 417","ASE25141700000","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 417","ASE25141700000","4-2-B03","","","","","","","—"],["VW26-214","T10491","V03839037JE","Sonda Lambda: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10491","V03839037JE","1-3-B01","","","","","","","—"],["VW26-215","VAG 1332/12","ASE46591200000","Sensor NOX: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332/12","ASE46591200000","1-2-C","","","","","","","—"],["VW26-216","3150","V03839300DR","Termosensor para la recirculacion de gases de escape","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3150","V03839300DR","4-2-B02","","","","","","","—"],["VW26-217","VAS 281 001","ASE28100100000","Soporte para caja de transmisiones","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 281 001","ASE28100100000","T (TALLER)","","","","","","","—"],["VW26-218","VAG1763/8A","ASE40146501000","Medicion de compresion","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG1763/8A","ASE40146501000","1-1-B","","","","","","","—"],["VW26-219","T10352/2","V03839124NL","Montar/Desmontar Arbol de levas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10352/2","V03839124NL","2-C-2","","","","","","","—"],["VW26-220","T10352/4","V03839310JB","extractor de variador arbol de levas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10352/4","V03839310JB","2-C-2","","","","","","","—"],["VW26-221","T10554","V03839310EM","Útil de retención del variador del árbol de levas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10554","V03839310EM","6-2-B02","","","","","","","—"],["VW26-222","T40267","V03839111FN","Inmovilización del elemento tensor","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40267","V03839111FN","6-2-B01","","","","","","","—"],["VW26-223","T40271","V03839111ET","Fijación de los piñones de cadena","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40271","V03839111ET","6-2-B02","","","","","","","—"],["VW26-224","T10504","V03839037KA","Fijación del árbol de levas para las operaciones de comprobación y ajuste de los tiempos de distribución","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10504","V03839037KA","6-2-B02","","","","","","","—"],["VW26-225","T10534","V03839124PG","Posicionamiento del pulsador de la palanca selectora en la posición de montaje","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10534","V03839124PG","5-2-B02","","","","","","","—"],["VW26-226","VAS 5570","ASE40901600000","Testear presión de combustible G247","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5570","ASE40901600000","2-E-01","","","","","","","—"],["VW26-227","T10545","V03839310DF","Montaje y desmontaje de los eyectores de aceite","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10545","V03839310DF","1-3-B01","","","","","","","—"],["VW26-228","10-222A/28-2","V03839111EA","Sustentar motor en posición para remover o colocar transmisión","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/28-2","V03839111EA","5-2-B03","","","","","","","—"],["VW26-229","10-222A/28","V03839111BS","Sustentar motor en posición para remover o colocar transmisión","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/28","V03839111BS","5-2-B03","","","","","","","—"],["VW26-230","VAS 294 019","ASE29401900000","Limpieza de tapa de cilintro y block","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 294 019","ASE29401900000","4-2-B02","","","","","","","—"],["VW26-231","VAS 6356","ASE40530000000","Módulo de medición","Avanzado Experto","VWAG","X","Sí","36 meses (ver PDF)","Sí – suspendida, p. 3","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAS 6356","ASE40530000060","1-1-E","","Mismo código VW, distinto POC. Actualizar referencia si corresponde. Mismo código VW, distinto POC. Actualizar referencia si corresponde. PDF suspende calibración. Base dice 36 meses; consultar VW antes de enviar.","","","","","No figura"],["VW26-232","2007","V03839200AD","PIEZA DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2007","V03839200AD","2-B-2","","","","","","","—"],["VW26-233","2040","V03839200AP","PRESIONADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2040","V03839200AP","2-A-2","","","","","","","—"],["VW26-234","30-14","V03839111JH","EXTRACTOR DE RULEMANES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-14","V03839111JH","1-2-D","","","","","","","—"],["VW26-235","3176","V03839300EL","CENTRADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3176","V03839300EL","2-B-2","","","","","","","—"],["VW26-236","3240","V03839303FB","SEPARAR RETÉN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3240","V03839303FB","2-A-2","","","","","","","—"],["VW26-237","3241","V03839303C","CONJUNTO DE COJINETE Y CUBO DE RUEDA (SEPARAR Y COLOCAR)","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3241","V03839303C","2-D-1","","","","","","","—"],["VW26-238","3282","V03839300AE","SOPORTE CAMBIO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282","V03839300AE","T (TALLER)","","","","","","","—"],["VW26-239","3305","V04025027TJ","ÚTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","3305","V03839306D","2-D-2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-240","3438","V03839037BH","COLOCaDOR DE RESORTE DE FRENO DE MANO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3438","V03839037BH","5-2-B02","","","","","","","—"],["VW26-241","10-206","V03839111HC","MANDRIL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-206","V03839111HC","1-2-D","","","","","","","—"],["VW26-242","12-551","V03839111JE","MANDRIL DE CENTRAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","12-551","V03839111JE","1-2-D","","","","","","","—"],["VW26-243","30-205","V03839111JG","ÚTIL DE PRESIÓN PARA LOS COJINETES DE RODILLOS CÓNICOS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-205","V03839111JG","2-B-2","","","","","","","—"],["VW26-244","3282/29","V03839303EK","PERNO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/29","V03839303EK","2-C-1","","","","","","","—"],["VW26-245","3282/31","V03839303CS","PLACA DE AJUSTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/31","V03839303CS","2-B-1","","","","","","","—"],["VW26-246","3282/33","V04025027PQ","PLACA DE AJUSTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","3282/33","V03839303DA","2-B-1","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-247","3282/39","V03839303DF","PLACA DE AJUSTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/39","V03839303DF","2-B-1","","","","","","","—"],["VW26-248","30-211A","V03839111KK","EXTRACTOR DEL EJE PRIMARIO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-211A","V03839111KK","2-B-2","","","","","","","—"],["VW26-249","VAS 6078","ASE46971900000","ALESOMETRO","Experto","VWAG","X","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6078","ASE46971900000","4-1-A02","","Está en kit, no en registro. Solicitar certificado/calibración.","","","","","No figura"],["VW26-250","VAS 251 605","ASE25160500000","TIRADOR INTERNO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 605","ASE25160500000","4-2-B03","","","","","","","—"],["VW26-251","VAS 251 621","ASE25162100000","SOPORTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 621","ASE25162100000","4-2-B03","","","","","","","—"],["VW26-252","VAG 1397B","ASE40110072000","VERIFICADOR DE TURBO","Experto","VWAG","","Sí","48 meses (1397A)","Sí – 48 m A; 36 m B, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAG 1397A","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. A: 48 meses; B: 36 meses (PDF). Confirmar equivalencia al kit.","","","","14 · AS-MB01","Sí – 1397A vigente"],["VW26-253","VAG 1687","ASE40110101000","COMPROBADOR PARA SISTEMAS SOBREALIMENTADOS","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1687","ASE40110101000","1-3-A01","","Registrado y vigente.","","","","15 · AS-MB02","Sí – vigente"],["VW26-254","VAG 1274B","ASE40110602000","COMPROBADOR DE SISTEMAS DE REFRIGERACIÓN","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1274B","ASE40110602000","1-1-C","","Registrado y vigente.","","","","13 · AS-CSR01","Sí – vigente"],["VW26-255","VAS 6721","ASE40129800000","MEDICIÓN DE VACIO PÁRA SERVOFRENO","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6721","ASE40129800000","1-1-A","","Registrado y vigente.","","","","20 · AS-MB08","Sí – vigente"],["VW26-256","VAS 1978C","ASE40151003000","CAJA REPARACIÓN ELÉCTRICA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 1978C","ASE40151003000","1-2-F","","","","","","","—"],["VW26-257","VAG 1274/8","ASE40153300000","ADAPTADOR DEPOSITO REFRIGERANTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1274/8","ASE40153300000","1-1-C","","","","","","","—"],["VW26-258","VAG 1274/9","ASE40153400000","ADAPTADOR PARA VAS 1274","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1274/9","ASE40153400000","1-1-C","","","","","","","—"],["VW26-259","VAS 1978/35","ASE40157800000","PUNTAS DE REPARACIÓN ELÉCTRICA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 1978/35","ASE40157800000","1-3-E02","","","","","","","—"],["VW26-260","VAG 1687/10","ASE40211101000","ADAPTADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1687/10","ASE40211101000","1-3-B02","","","","","","","—"],["VW26-261","VAS 5187","ASE40450001000","TESTEADOR DE BOMBAS","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5187","ASE40450001000","1-1-D","","Registrado y vigente.","","","","16 · AS-MB04","Sí – vigente"],["VW26-262","VAS 6096","ASE40451000000","CARGADOR PARA SISTEMAS DE REFRIGERACIÓN AGUA","Experto","VWAG","","Sí","36 meses","No expreso; kit marca Sí","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6096","ASE40451000000","1-2-B","","Figura vigente con falla I0630326. Confirmar reparación y control.","","","","25 · AS-MB13 (falla)","Sí – informe de falla"],["VW26-263","VAS 6330A","ASE40455001000","TESTER PARA RETORNO DE SIST.DE COMBUSTIBLE","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6330","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. Registrado y vigente.","","","","18 · AS-MB06","Sí – vigente"],["VW26-264","VAS 6262/4","ASE40910100000","ADAPTADOR DE LLENADO DE ACIETE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/4","ASE40910100000","4-2-B03","","","","","","","—"],["VW26-265","VAS 6262/6","ASE40910300000","ADAPTADOR DE LLENADO DE ACIETE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/6","ASE40910300000","1-2-C","","","","","","","—"],["VW26-266","VAS 6262/7","ASE40910400000","ADAPTADOR DE LLENADO DE ACIETE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/7","ASE40910400000","1-2-C","","","","","","","—"],["VW26-267","VAG 1869/2","ASE41110800000","PINZA DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1869/2","ASE41110800000","2-C-2","","","","","","","—"],["VW26-268","VAG 1582A","ASE41114202000","EXTRACTOR DE RODAMIENTOS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAG 1582A","ASE41114201000","4-3-C01","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-269","VAG 1582/3A","ASE41114902000","MANGUITO EXTRACTOR V","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAG 1582/3A","ASE41114901000","4-3-C01","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-270","VAG 1582/4A","ASE41115002000","HERRAMIENTA FOX","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAG 1582/4A","ASE41115001000","4-3-C01","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-271","VAG 1594E","ASE44105002000","JGO.CONECTORES AUXILIARES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1594E","ASE44105002000","1-1-E","","","","","","","—"],["VW26-272","VAS 5056D","ASE44201804000","COMPROBADOR DE AIRBAG","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5056D","ASE44201804000","1-2-A","","","","","","","—"],["VW26-273","VAS 5232/1","ASE44202100000","Adaptador del airbag VAS 5232/1","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5232/1","ASE44202100000","2-E-1","","","","","","","—"],["VW26-274","VAS 5056/14","ASE44203400000","Adaptador de Airbag","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5056/14","ASE44203400000","1-2-A","","","","","","","—"],["VW26-275","VAS 6229","ASE44205000000","ADAPTADOR PARA AIRBAG","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6229","ASE44205000000","2-E-1","","","","","","","—"],["VW26-276","VAS 6282","ASE44205400000","ADAPTADOR PARA AIRBAG","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6282","ASE44205400000","2-E-1","","","","","","","—"],["VW26-277","VAS 6594","ASE46974000000","CALIBRE 300mm","Experto","VWAG","x","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6594","ASE46974000000","5-1-A02","","Está en kit, no en registro. Solicitar certificado/calibración.","","","","","No figura"],["VW26-278","T10007B","V03839310JQ","REFRACTÓMETRO","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7; interna","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10007B","V03839310JQ","1-1-B","","Está en kit, no en registro. Confirmar versión y calibración interna.","","","","","No figura"],["VW26-279","T10029","V03839037RA","EXTRACTOR DE CABLES DE BUJÍA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10029","V03839037RA","1-2-D","","","","","","","—"],["VW26-280","T10055","V03839124BJ","EXTRACTOR DE INYECTORES DE TAPA DE CILINDROS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10055","V03839124BJ","2-C-1","","","","","","","—"],["VW26-281","T10093","V03839124EF","CENTRADORES DESPLAZAR PANEL FRONTAL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10093","V03839124EF","2-E-2","","","","","","","—"],["VW26-282","T10101A","V03839124EL","JUEGO MAESTRO DE TUERCAS DE SEGURIDAD","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10101A","V03839124EL","1-3-E01","","","","","","","—"],["VW26-283","T10149","V03839124FG","SOPORTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10149","V03839124FG","6-1-A03","","","","","","","—"],["VW26-284","T10176","V03839037NM","ÚTIL DE PRESIPON","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10176","V03839037NM","2-B-2","","","","","","","—"],["VW26-285","T10190","V03839124HT","JUEGO MAESTRO DE TUERCAS DE SEGURIDAD","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10190","V03839124HT","1-3-E02","","","","","","","—"],["VW26-286","T10205A","V03839037RT","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10205A","V03839037RT","1-3-G01","","","","","","","—"],["VW26-287","T10208A","V03839310JD","ÚTIL DE ENCAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10208A","V03839310JD","2-D-1","","","","","","","—"],["VW26-288","T10254","V03839037M","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10254","V03839037M","2-E-2","","","","","","","—"],["VW26-289","T10255","V03839037N","INMOVILIZAR EL ÁRBOL EQUILIBRADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10255","V03839037N","1-2-C","","","","","","","—"],["VW26-290","T10259","V03839037S","Útil de presión","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10259","V03839037S","2-D-2","","","","","","","—"],["VW26-291","T10260","V03839037T","ÚTIL DE PRESION","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10260","V03839037T","2-E-2","","","","","","","—"],["VW26-292","T10302","V03839124KF","COLOCADOR DE RETENES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10302","V03839124KF","2-A-2","","","","","","","—"],["VW26-293","T10303","V03839124LR","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10303","V03839124LR","1-2-C","","","","","","","—"],["VW26-294","T10313","V03839124MB","JUEGO MAESTRO DE TUERCAS DE SEGURIDAD","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10313","V03839124MB","1-3-E01","","","","","","","—"],["VW26-295","T10323","V03839124MF","UTIL DE APOYO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10323","V03839124MF","2-A-2","","","","","","","—"],["VW26-296","T10356A","V03839037DC","UTIL DE APOYO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10356A","V03839037DC","2-D-1","","","","","","","—"],["VW26-297","T10360","V03839124JC","HERRAMIENTA 12mm","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10360","V03839124JC","6-1-A02","","","","","","","—"],["VW26-298","T10369","V03839124CE","KIT EXTRACTOR escobillas limpiaparabrisas","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10369","V03839124CE","1-3-D","","","","","","","—"],["VW26-299","T10373A","V03839310ES","EXTRACTOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10373A","V03839310ES","1-3-B03","","","","","","","—"],["VW26-300","T10374","V03839124MQ","PLACA DE COTA FINAL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10374","V03839124MQ","2-B-2","","","","","","","—"],["VW26-301","T10376","V03839037PJ","UTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10376","V03839037PJ","2-B-2","","","","","","","—"],["VW26-302","T10406","V03839037BN","PERNOS GUIAS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10406","V03839037BN","1-3-B01","","","","","","","—"],["VW26-303","T10407","V03839037BM","HERRAMIENTA DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10407","V03839037BM","1-2-C","","","","","","","—"],["VW26-304","T10415","V03839037CE","PUNTA PARA INYECTORES DIESEL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10415","V03839037CE","4-3-C02","","","","","","","—"],["VW26-305","T10420A","V03839310NQ","EXTRACTOR SELLO DE ACEITE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10420A","V03839310NQ","5-2-B01","","","","","","","—"],["VW26-306","T10421","V03839037CD","REMOVEDOR DE SELLOS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10421","V03839037CD","5-2-B02","","","","","","","—"],["VW26-307","T10430","V03839037SL","ÚTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10430","V03839037SL","2-C-2","","","","","","","—"],["VW26-308","T10435","V03839037SP","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10435","V03839037SP","1-2-A","","","","","","","—"],["VW26-309","T10466","V03839037FN","CENTRADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10466","V03839037FN","5-1-A01","","","","","","","—"],["VW26-310","T10531","V03839124NM","HERRAMIENTA DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10531","V03839124NM","5-1-A01","","","","","","","—"],["VW26-311","T40012","V03839111NC","ADAPTADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40012","V03839111NC","5-3-C01","","","","","","","—"],["VW26-312","T40094B","V03839141QC","HERRAMIENTA DE MONTAJE DEL ÁRBOL DE LEVAS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40094B","V03839141QC","1-3-F01","","","","","","","—"],["VW26-313","T40100","V03839111BJ","REGLAS DE COMPARACIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40100","V03839111BJ","1-3-C03","","","","","","","—"],["VW26-314","T40195","V03839111CS","EXTRACTOR DE RETENES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40195","V03839111CS","1-3-C01","","","","","","","—"],["VW26-315","T40199","V03839141CD","Perno guía","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40199","V03839141CD","1-3-B01","","","","","","","—"],["VW26-316","T50038","V04025028SL","Útil de presión","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T50038","V03839900B","2-D-2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-317","VW309A","V03839140BM","PLACA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW309A","V03839140BM","5-5-E03","","","","","","","—"],["VW26-318","VW353","V03839140BP","RECEPCIÓN CAMBIO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW353","V03839140BP","5-5-E03","","","","","","","—"],["VW26-319","VW411","V03839140DS","UTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW411","V03839140DS","5-2-B01","","","","","","","—"],["VW26-320","VW418A","V03839140EC","TUBO DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW418A","V03839140EC","2-D-2","","","","","","","—"],["VW26-321","VW423","V04025028FH","TUBO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VW423","V03839140EL","1-3-C01","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-322","VW455","V03839140FC","PIEZA DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW455","V03839140FC","2-D-2","","","","","","","—"],["VW26-323","VW472/2","V03839140HA","SEPARADORES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW472/2","V03839140HA","1-2-D","","","","","","","—"],["VW26-324","VW510","V03839140AC","PRESIONADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW510","V03839140AC","2-A-2","","","","","","","—"],["VW26-325","VW511","V03839140FK","PRESIONADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW511","V03839140FK","2-A-2","","","","","","","—"],["VW26-326","VAS 6418","ASE40403000000","LIMPIADOR ULTRASÓNICO DE INYECTORES","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6418","ASE40403000000","5-3-C02","","","","","","","—"],["VW26-327","VAS 6418/1","ASE40403100000","BANDEJA MODULO LIMPIADOR","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6418/1","ASE40403100000","5-3-C02","","","","","","","—"],["VW26-328","VAS 6418/3","ASE40403200000","BANDEJA DE REGISTRO DIESEL","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6418/3","ASE40403200000","5-3-C02","","","","","","","—"],["VW26-329","VAS 6550A","ASE40460001000","MEDIDOR DE PRESIÓN DE COMBUSTIBLE NAFTEROS","Experto","VWAG","X","Sí","36 meses","Sí – 36 m, pp. 5 y 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6550A","ASE40460001000","1-1-B","","PDF incluye VAG 1318 y VAS 6550; validar modelo del kit.","","","","17 · AS-MB05","Sí – VAS 6550 vigente"],["VW26-330","VAS 5190A","ASE43504001000","EXTRACTOR DE COMBUSTIBLE","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5190A","ASE43504001000","T (TALLER)","","","","","","","—"],["VW26-331","VAS 6079","ASE46972000000","Reloj Comparador","Experto","VWAG","X","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6079","ASE46972000000","4-1-A02","","Buscar VAS 6079. El VAS 6341 figura con falla; validar alternativa.","","","","23 · AS-MB11 (otro modelo; falla)","Otro: VAS 6341 con falla"],["VW26-332","VW387","V03839140A","SOPORTE UNIVERSAL PARA COMPARADOR","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW387","V03839140A","1-3-B03","","","","","","","—"],["VW26-333","3145","V03839300AT","Útil de retención","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3145","V03839300AT","2-D-1","","","","","","","—"],["VW26-334","VAS 6362","ASE46702000000","Desmontaje/Montaje de Motor","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6362","ASE46702000000","2-A-2","","","","","","","—"],["VW26-335","T50069","V03839900EK","Desmontaje/Montaje de Motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T50069","V03839900EK","5-2-B02","","","","","","","—"],["VW26-336","VAS 6095/1","ASE45605000000","Desmontaje/Montaje de Motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6095/1","ASE45605000000","SALA MOTORES","","","","","","","—"],["VW26-337","VAS 6095/1-14A","ASE45606401000","Desmontaje/Montaje de Motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6095/1-14A","ASE45606401000","4-1-A03","","","","","","","—"],["VW26-338","T10388","V03839037TG","Extraer soporte de motor lado Izquierdo","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10388","V03839037TG","4-2-B02","","","","","","","—"],["VW26-339","10-222A/2","V03839141EH","Sustentar motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/2","V03839141EH","2-C-2","","","","","","","—"],["VW26-340","10-222A/3","V03839111FT","Sustentar motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/3","V03839111FT","6-3-C02","","","","","","","—"],["VW26-341","10-222A/32","V03839111EP","Sustentar motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/32","V03839111EP","5-5-D01","","","","","","","—"],["VW26-342","T40049","V03839111RF","Arbol equilibrador: montar desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40049","V03839111RF","5-2-B01","","","","","","","—"],["VW26-343","T40237","V03839111CJ","Arbol equilibrador: montar desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40237","V03839111CJ","1-3-B01","","","","","","","—"],["VW26-344","T40309","V03839141DR","Tapa de cilindro: desmontaje culata lado derecho","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40309","V03839141DR","1-3-B02","","","","","","","—"],["VW26-345","VAG 1331A","ASE44025101070","Torquímetro (descripción del kit inconsistente)","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 4","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1331A","ASE44025101070","2-B-2","","Descripción de base incorrecta; corresponde a torquímetro. Verificar certificado y fecha real (archivo 1111.pdf).","","","","6 · TOR-02","Sí – TOR-02 vigente"],["VW26-346","T40310A","V04025029N","Cadena de arboles de levas: montar y desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: T40310","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW.","","","","","—"],["VW26-347","T40316","V03839141DS","Cadena de arboles de levas: montar y desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40316","V03839141DS","1-3-B01","","","","","","","—"],["VW26-348","T40313","V03839141EB","Tren intermediario de bancada lado derecho & izquierdo","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40313","V03839141EB","1-3-B02","","","","","","","—"],["VW26-349","2068A","V03839200BG","Tren intermediario de bancada lado derecho & izquierdo","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2068A","V03839200BG","1-3-B02","","","","","","","—"],["VW26-350","T10459","V03839124KJ","Tapa de cierre de embrague: montar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10459","V03839124KJ","2-D-2","","","","","","","—"],["VW26-351","3282/67","V03839303EJ","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/67","V03839303EJ","2-C-1","","","","","","","—"],["VW26-352","T10038","V03839124CS","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10038","V03839124CS","1-3-C02","","","","","","","—"],["VW26-353","T10179","V03839124FQ","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10179","V03839124FQ","1-3-C01","","","","","","","—"],["VW26-354","T10061","V03839037DJ","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10061","V03839037DJ","1-3-B01","","","","","","","—"],["VW26-355","T10525","V03839124NS","Embrague doble: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10525","V03839124NS","6-2-B03","","","","","","","—"],["VW26-356","VAG 1310A","ASE40118500000","Tester para verificacion de presion de frenos","Experto","VWAG","","Sí","48 meses","Sí – 48 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1310A","ASE40118500000","ENCIMA ARMARIO 1","","Está en kit, no en registro. Solicitar certificado/calibración.","","","","","No figura"],["VW26-357","VAS 6430/1A","ASE42321101000","Soporte básico para dispositivo de ajuste","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/1A","ASE42321101000","T (TALLER)","","","","","","","—"],["VW26-358","VAS 6430/8","ASE42321800000","base movil","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/8","ASE42321800000","T (TALLER)","","","","","","","—"],["VW26-359","VAS 6430/3","ASE42321300000","Dispositivo de calibración ACC + DLA","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/3","ASE42321300000","T (TALLER)","","","","","","","—"],["VW26-360","VAS 6430/4","ASE42321400000","Dispositivo de calibracion para asistente mantenimiento carril","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/4","ASE42321400000","T (TALLER)","","","","","","","—"],["VW26-361","VAS 611 007","ASE61100700000","Sistema de medición electrónico para ajuste de árbol de levas","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (observación: se pedirá)","VAS 611 007","ASE61100700000","SE PEDIRA","","El kit dice Sí, pero ubicación dice SE PEDIRÁ. Confirmar disponibilidad.","","","","","—"],["VW26-362","VAS 611 007/14","ASE61100800N00","Adaptador","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (observación: se pedirá)","VAS 611 007/14","ASE61100800N00","SE PEDIRA","","El kit dice Sí, pero ubicación dice SE PEDIRÁ. Confirmar disponibilidad.","","","","","—"],["VW26-363","VAS 6523A","ASE46974501000","Medidor coeficiente fricción","Experto","VWAG","","Sí","36 meses","Sí – familia, 36 m, p. 4","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6523A","ASE46974501000","1-2-D","","Está en kit, no en registro. Solicitar certificado/calibración.","","","","","No figura"]],"Jujuy":[["VW26-001","3036","V03839300BR","CONTRASOPORTE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3036","V03839300BR","Panel B","","","","","","","—"],["VW26-002","3093","V03839300EC","PINZAS PARA TUBOS FLEXIBLES DE HASTA 40MM","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3093","V03839300EC","Modulo 10 C1","","","","","","","—"],["VW26-003","3094","V03839300A","PINZAS ESTRANGULADORAS PARA TUBOSFLEXIBLES HASTA Ø25MM","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3094","V03839300A","Panel C","","","","","","","—"],["VW26-004","3217","V03839303L","LLAVE TUERCA CONJUNTO A FORADO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3217","V03839303L","Panel B","","","","","","","—"],["VW26-005","3220","V03839303N","LLAVE ARTICULADA","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3220","V03839303N","Modulo 2 A1","","","","","","","—"],["VW26-006","3359","V03839306CG","ÚTIL BLOQUEO POLEA ÁRBOL DE LEVAS Y BIPOLEA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3359","V03839306CG","Modulo 10 C1","","","","","","","—"],["VW26-007","3371","V04025024CA","CALIBRE DE AJUSTE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3371","V04025024CA","Modulo 3 C1","","","","","","","—"],["VW26-008","3392","V03839306ED","ALICATE DESENCAJAR REVESTIMIENTO PUERTA","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3392","V03839306ED","Panel B","","","","","","","—"],["VW26-009","3409","V03839037BG","REMOVEDOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3409","V03839037BG","Modulo 1 D3","","","","","","","—"],["VW26-010","3415","V03839300G","SUJETAR POLEAS Y PIÑONES","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3415","V03839300G","Panel B","","","","","","","—"],["VW26-011","3417","V03839306ER","EXTRACTOR DE FILTRO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3417","V03839306ER","Panel C","","","","","","","—"],["VW26-012","80-200","V03839111FP","PALANCA SOLTAR GRAPAS GUARNECIDO","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","80-200","V03839111FP","Modulo 1 D3","","","","","","","—"],["VW26-013","10-222B","V03839310LR","SUJETA MOTOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222B","V03839310LR","Panel A","","","","","","","—"],["VW26-014","10-222A/10","V03839037AQ","GANCHO","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/10","V03839037AQ","Taller","","","","","","","—"],["VW26-015","10 -222A/12","V03839037AR","GRILLETE","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10 -222A/12","V03839037AR","Panel A","","","","","","","—"],["VW26-016","10 -222/16A","V03839200CE","ADAPTADOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: 10 -222A/16","","","","","Mismo POC; código distinto. Confirmar identificación.","","","","","—"],["VW26-017","10-222A/18","V03839111HN","ADAPTADOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/18","V03839111HN","Panel A","","","","","","","—"],["VW26-018","10-222A/20","V03839111FD","ADAPTADORES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/20","V03839111FD","Panel A","","","","","","","—"],["VW26-019","10-222A/29","V03839111CA","ADAPTADORES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/29","V03839111CA","Panel A","","","","","","","—"],["VW26-020","2024B","V03839310LS","DESPLAZAR COLGADO EL GRUPO MOTOPROPULSOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: 2024A","","","","","Mismo POC; código distinto. Confirmar identificación.","","","","","—"],["VW26-021","3190A","V03839300EM","MANDRIL DE CENTRAJE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3190A","V03839300EM","Panel C","","","","","","","—"],["VW26-022","3287A","V03839300S","EXTRACTOR","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3287A","V03839300S","Panel B","","","","","","","—"],["VW26-023","VAG 1345A","ASE40120101000","MEDIDOR DE PRESIÓN DE ACEITE","Básico Avanzado Experto","VWAG","X","No","","Sí – 36 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAG 1345A / 1342","","","","","Confirmar cuál está físicamente; registro indica VAG 1342. Confirmar cuál está físicamente; registro indica VAG 1342. PDF identifica VAG 1342; verificar versión de base 1345A.","","","","","Sí – VAG 1342 vigente"],["VW26-024","VAS 6762/45","ASE44711400000","PUNTA DE PRUEBA","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6762/45","ASE44711400000","Modulo 1 E1 VAG 1527 B VAS 6839","","","","","","","—"],["VW26-025","VAS 6150G","ASE99520676059","Equipos de diagnóstico (ESPAÑOL)","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6150G","ASE99520676059","Taller","","","","","","","—"],["VW26-026","VAS 6154B","ASE40543103000","Cabezal de equipo de diagnostico (módulo wifi)","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6154B","ASE40543103000","Modulo 4 A1","","","","","","","—"],["VW26-027","VAG 1752/1","ASE40600200000","COMPRESOR DE ESPIRALES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1752/1","ASE40600200000","Panel D","","","","","","","—"],["VW26-028","VAG 1752/5","ASE40600600000","PATILLA DE SUJECIÓN DE ESPIRALES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1752/5","ASE40600600000","Modulo 1 B3","","","","","","","—"],["VW26-029","VAG 1752/7","ASE40601500000","PINZAS PARA ESPIRALES","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1752/7","ASE40601500000","Modulo 1 B4","","","","","","","—"],["VW26-030","VAS 6622A","ASE41716501000","RECOLECTOR DE ACEITE","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6622A","ASE41716501000","Taller","","","","","","","—"],["VW26-031","VAS 761 003","ASE76100300000","Equipo de carga y purga de frenos","Básico Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 4: 5234","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 761 003","ASE76100300000","Cuarto HHEE","","Base admite VAS 5234/6860; PDF 36 meses para ambos.","","","","","Sí – VAS 5234 vigente"],["VW26-032","VAG 1332A","ASE44027101000","TORQUIMETRO 40-200 NM","Básico Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 4","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332A","ASE44027101000","Modulo 2 A2","","Versión anterior registrada.","","","","","Sí – TOR-01 vigente"],["VW26-033","VAS GRX / VAS 6161A + cargador de baterías","VAS GRX 3000 / ASE44704201000 (VAS 6161A) + cargador de baterías","Estación de diagnóstico, carga, recuperación y ensayo de baterías / Comprobador + cargador de batería","Básico Avanzado Experto","Midtronics Argentina / VWAG","X","Sí","36 meses","No expreso; kit marca Sí","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS GRX / VAS 6161A + cargador de baterías","VAS GRX 3000 / ASE44704201000 (VAS 6161A) + cargador de baterías","Taller","","Base indica HHEE a calibrar; PDF no menciona código expresamente. Confirmar alcance.","","","","","Sí – VAS 6161A, vigente"],["VW26-034","3122C","V04025027ND","Llave saca bujia","Básico Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3122C","V04025027ND","Modulo 2 A1","","","","","","","—"],["VW26-035","VAS 895015","ASE89501500000","Espatulas tablero","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 895015","ASE89501500000","VAS 895015 Modulo 10 E1","","","","","","","—"],["VW26-036","T10538","V03839124PM","Extractor difusores centrales","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10538","V03839124PM","Modulo 10 B1","","","","","","","—"],["VW26-037","T10236","V03839124HK","Saca clip plancha de abordo","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10236","V03839124HK","Modulo 2 B3","","","","","","","—"],["VW26-038","T10518A","V03839310FL","Saca clip manijon de techo","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10518A","V03839310FL","Modulo 1 A1","","","","","","","—"],["VW26-039","T40233","V03839111GD","Espatula tapizado de techo","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40233","V03839111GD","Modulo 1 D2","","","","","","","—"],["VW26-040","T40280","V03839111GA","Saca clip pilar \"A\"","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40280","V03839111GA","Modulo 10 C1","","","","","","","—"],["VW26-041","VAS 761 001","ASE76100100000","Ki Herramientas para pastillas de frenos","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 761 001","ASE76100100000","Modulo10 D1","","","","","","","—"],["VW26-042","T10014","V03839037FS","Soporte T10014","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10014","V03839037FS","Panel D","","","","","","","—"],["VW26-043","T10022","V03839037RL","COLOCADOR BOMBA DE ACEITE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10022","V03839037RL","Modulo 3 B2","","","","","","","—"],["VW26-044","T10027A","V03839124BF","PASADOR GALGA PALANCA DE CAMBIO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10027A","V03839124BF","Modulo 1 A3","","","","","","","—"],["VW26-045","T10050","V03839037DA","Posicionador del cigüeñal T10050","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10050","V03839037DA","Modulo 3 C2","","","","","","","—"],["VW26-046","T10051A","V03839310LJ","LLAVE RETENER POLEA EQUILIBRADA DE ÁRBOL LEVAS","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10051A","V03839310LJ","Panel B","","","","","","","—"],["VW26-047","T10052","V03839124BH","EXTRACTOR POLEA EQUILIBRADA ÁRBOL LEVAS","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10052","V03839124BH","Modulo 2 B3","","","","","","","—"],["VW26-048","T10057","V03839037EA","EXTRACTOR DE RADIO NAVEGADOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10057","V03839037EA","Modulo 10 C1","","","","","","","—"],["VW26-049","T10060A","V03839037LK","Traba tensor PoliV","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10060A","V03839037LK","Modulo 1 A3","","","","","","","—"],["VW26-050","T10118","V03839037RC","Desmontar sensor de presión de combustible","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10118","V03839037RC","Panel D","","","","","","","—"],["VW26-051","T10145","V03839037DH","EMPUJADOR PISTÓN PINZA DE FRENO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10145","V03839037DH","Panel B","","","","","","","—"],["VW26-052","T10165","V03839124GG","COMPRESOR DE PISTON DE FRENO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10165","V03839124GG","Panel D","","","","","","","—"],["VW26-053","T10170A","V03839124GE","PUESTA A PUNTO DEL CIGÜEÑAL","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10170A","V03839124GE","Modulo 1 C3","","","","","","","—"],["VW26-054","T10172B","V04025025RT","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10172B","V04025025RT","Modulo 3 A1","","","","","","","—"],["VW26-055","T10202","V03839037QH","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10202","V03839037QH","Panel B","","","","","","","—"],["VW26-056","T10265","V03839037AE","PALANCA PARA LA RETENCIÓN DEL RODILLO TENSOR DE LA CORREA DE DISTRIBUCIÓN","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10265","V03839037AE","Modulo 3 B1","","","","","","","—"],["VW26-057","T10340","V03839124AQ","PERNO","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10340","V03839124AQ","Modulo 2 A1","","","","","","","—"],["VW26-058","T10370","V03839124HD","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10370","V03839124HD","Modulo 1 A3","","","","","","","—"],["VW26-059","T10383","V03839124ML","CUÑAS","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10383","V03839124ML","Modulo 1 D1","","","","","","","—"],["VW26-060","T10385","V03839037FC","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10385","V03839037FC","Modulo 1 A2","","","","","","","—"],["VW26-061","T10389","V03839037RJ","ÚTIL DE MONTAJE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10389","V03839037RJ","Panel D","","","","","","","—"],["VW26-062","T10405","V03839037BP","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10405","V03839037BP","Modulo 1 A2","","","","","","","—"],["VW26-063","T10468","V03839037FM","PLANCHA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10468","V03839037FM","Modulo 1 C3","","","","","","","—"],["VW26-064","T10475","V03839037GQ","Herramienta de retención","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10475","V03839037GQ","Panel B","","","","","","","—"],["VW26-065","T10476A","V03839310EC","Herramienta de montaje","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10476A","V03839310EC","Modulo 2 A2","","","","","","","—"],["VW26-066","T10477","V03839037GD","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10477","V03839037GD","Modulo 2 A1","","","","","","","—"],["VW26-067","T10478B","V03839037GA","Dispositivo desmontaje","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10478B","V03839037GA","Modulo 10 A1","","","","","","","—"],["VW26-068","T10487","V04025027PR","ÚTIL DE PRESIÓN","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10487","V04025027PR","Modulo 2 A1","","","","","","","—"],["VW26-069","T10494","V03839037KD","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10494","V03839037KD","Modulo 2 A1","","","","","","","—"],["VW26-070","T10499A","V03839310GL","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10499A","V03839310GL","Modulo 2 A1","","","","","","","—"],["VW26-071","T10500","V03839037JT","LLAVE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10500","V03839037JT","Modulo 2 A1","","","","","","","—"],["VW26-072","T10530","V03839124PC","Extractor de bobina motor 1.6 MSI/UP","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10530","V03839124PC","Modulo 3 A1","","","","","","","—"],["VW26-073","T40011","V03839111AP","TRABA","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40011","V03839111AP","Modulo 1 A1","","","","","","","—"],["VW26-074","T40055","V03839141E","EXTRACTOR DE LINEAS DE COMBUSTIBLE","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40055","V03839141E","Modulo 1 D4","","","","","","","—"],["VW26-075","T40091A","V03839142DF","SOPORTE MOTOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40091A","V03839142DF","Panel C","","","","","","","—"],["VW26-076","T40093C","V03839141TC","ACCESORIO PARA SOPORTE MOTOR","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40093C","V03839141TC","Panel C","","","","","","","—"],["VW26-077","BRT02023","BR T02 023","Plantilla parabrisas Amarok","Básico Avanzado Experto","VWB","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","BRT02023","BR T02 023","Modulo 10 A","","","","","","","—"],["VW26-078","T10549","V03839310DP","Extractor tapon de carter motor 2.0 nueva generacion","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10549","V03839310DP","Modulo 1 A1","","","","","","","—"],["VW26-079","VAS 852 015","ASE85201500000","Juego de cuña de plástico","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 852 015","ASE85201500000","Modulo 10 F1","","","","","","","—"],["VW26-080","VAS 6343","ASE46973100000","Calibre para medición de discos de freno","Básico Avanzado Experto","VWAG","","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6343","ASE46973100000","Modulo 10 F1","","El respaldo dice Compra. Verificar certificado.","","","","","Sí – vigente"],["VW26-081","VAS 6262A","ASE40134601000","Adaptador para llenado de aceite","Básico Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (duplicada)","VAS 6262A","ASE40134601000","Modulo 5 D","","Dos filas del mismo código/POC; depurar duplicado.","","","","","—"],["VW26-082","2003","V03839200N","Anillo","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2003","V03839200N","Modulo 3 A2","","","","","","","—"],["VW26-083","2010","V03839200A","ÚTIL DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2010","V03839200A","Modulo 1 D2","","","","","","","—"],["VW26-084","2036","V03839111AJ","COLOCADOR DE VÁLVULAS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2036","V03839111AJ","Panel B","","","","","","","—"],["VW26-085","3002","V03839200L","ÚTIL DE PRESIÓN PARA EL DESMONTAJE LOS PIÑONES DE LA CAJA DE CAMBIOS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3002","V03839200L","Modulo 3 A2","","","","","","","—"],["VW26-086","3067","V03839300BS","SUJETAR VOLANTE MOTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3067","V03839300BS","Modulo 1 B1","","","","","","","—"],["VW26-087","3070","V03839300CL","Perno guía 3070","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3070","V03839300CL","Modulo 3 A1","","","","","","","—"],["VW26-088","3083","V04025024BP","EXTRACTOR DE SELLOS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3083","V04025024BP","Modulo 1 D4","","","","","","","—"],["VW26-089","3203","V03839140K","EXTRACTOR ANILLO RETEN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3203","V03839140K","Modulo 3 A1","","","","","","","—"],["VW26-090","3301","V03839300AF","CASQUILLO/EMPUJADOR CON TORNILLO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3301","V03839300AF","Panel C","","","","","","","—"],["VW26-091","3310","V03839306AT","EMBOCADURA LLAVE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3310","V03839306AT","Modulo 1 A2","","","","","","","—"],["VW26-092","3320","V03839306AM","LLAVE PARA REGLAJE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3320","V03839306AM","Modulo 1 B2","","","","","","","—"],["VW26-093","3337","V03839306BN","JUEGO DE LLAVES PARA SONDAS LAMBDA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3337","V03839306BN","Modulo 2 D1","","","","","","","—"],["VW26-094","3346","V03839300T","Útil de montaje","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3346","V03839300T","Panel D","","","","","","","—"],["VW26-095","3356","V03839306CN","RODILLO DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3356","V03839306CN","Modulo 2 B3","","","","","","","—"],["VW26-096","3364","V03839306CQ","EXTRACTOR DE SELLOS DE VÁSTAGO DE VÁLVULA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3364","V03839306CQ","Panel D","","","","","","","—"],["VW26-097","3365","V03839306CR","COLOCADOR DE SELLOS DE VÁSTAGO DE VÁLVULAS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3365","V03839306CR","Panel D","","","","","","","—"],["VW26-098","3399","V03839306EE","ÚTIL DE MONTAJE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3399","V03839306EE","Panel D","","","","","","","—"],["VW26-099","3400","V03839306DB","LLAVE PARA POLEA ALTERNADOR DE GIRO LIBRE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3400","V03839306DB","Modulo 1 A3","","","","","","","—"],["VW26-100","3410","V03839306EP","LLAVE PARA TORNILLOS DE BALANCINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3410","V03839306EP","Modulo 1 A3","","","","","","","—"],["VW26-101","3424","V03839306FJ","Esparcidor","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3424","V03839306FJ","Modulo 3 C2","","","","","","","—"],["VW26-102","3456","V04025024CM","Útil de presión","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3456","V04025024CM","Modulo 3 B1","","","","","","","—"],["VW26-103","40-21","V03839111KD","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","40-21","V03839111KD","Modulo 2 B2","","","","","","","—"],["VW26-104","30-100","V03839111JL","Casquillo de embutición","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-100","V03839111JL","Modulo 3 C2","","","","","","","—"],["VW26-105","30-555","V03839900TN","Herramienta de presion","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-555","V03839900TN","Modulo 3 A2","","","","","","","—"],["VW26-106","40-204A","V03839111KL","Mordaza","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","40-204A","V03839111KL","Modulo 3 B1","","","","","","","—"],["VW26-107","VAG 1763B","ASE40143002000","MED. COMPRESIÓN NAFTADIES","Avanzado Experto","VWAG","","Sí","36 meses (1763)","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAG 1763","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. Confirmar equivalencia 1763/1763B; PDF 36 meses.","","","","","Sí – VAG 1763 vigente"],["VW26-108","VAS 6122","ASE40451200000","JUEGO DE TAPONES DE CIERRE PARA MOTORES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6122","ASE40451200000","Modulo 3 D2","","","","","","","—"],["VW26-109","VAS 6394A","ASE40456001000","Tester alta presion","Avanzado Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6394A","ASE40456001000","Modulo 3 D1 POC 0004886505","","El respaldo dice Compra. Verificar certificado.","","","","","Sí – VAS 6394 vigente"],["VW26-110","VAS 6684","ASE40463100000","Equipo de medición de cantidades en retorno VAS 6684","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6684","ASE40463100000","Modulo 3 D2","","","","","","","—"],["VW26-111","VAS 5256","ASE40900600000","ADAPTADOR 2 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5256","ASE40900600000","Modulo 1 E2","","","","","","","—"],["VW26-112","VAS 5257","ASE40900800000","ADAPTADOR 3 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5257","ASE40900800000","Modulo 1 E2","","","","","","","—"],["VW26-113","VAS 5258A","ASE40900901000","ADAPTADOR 4 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5258A","ASE40900901000","Modulo 1 E2","","","","","","","—"],["VW26-114","VAS 5261","ASE40901200000","ADAPTADOR 5 PINES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5261","ASE40901200000","Modulo 1 E2","","","","","","","—"],["VW26-115","VAS 5565","ASE40901400000","Adaptador para módulo de medición / osciloscopio digital con memoria DSO (5 polos) VAS 5565","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5565","ASE40901400000","Modulo 1 E2","","","","","","","—"],["VW26-116","VAS 6380B","Boletín Informativo WS 001_22 - Equipamiento de taller (ASE41006002000)","Estación de A/A","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 8 (peso)","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6380B / 6415","","","","","Registro identifica 6415. Confirmar homologación y alcance. Registro identifica 6415. Confirmar homologación y alcance. Verificar calibración de peso y alcance.","","","","","Sí – VAS 6415 vigente"],["VW26-117","VAS 6127A","ASE41011201000","Maletín útiles de desbloqueo VAS 6127A","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6127A","ASE41011201000","Modulo 4 A1","","","","","","","—"],["VW26-118","VAS 6201A (Discontinuado) Adquirir equivalente en mercado","ASE41835001000 (Discontinuado) Sólo equivalente en mercado","BUSCAFUGAS DE AIRE ACONDICIONADO","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6201A","","","","","Base indica discontinuado y equivalente de mercado. Conservar si operativo.","","","","","—"],["VW26-119","VAG 1332/6","ASE44027300000","ACC. DE TORQUIMETRO VAS 1332","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332/6","ASE44027300000","Modulo 1 A1","","","","","","","—"],["VW26-120","VAG 1634B","ASE45145502000","ALICATE PARA GANCHOS DE TAPICERÍA","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1634B","ASE45145502000","Modulo 1 B1","","","","","","","—"],["VW26-121","VAS 1682A","ASE45147201000","Tenazas","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAG 1682A","","","","","Mismo POC; código distinto. Confirmar identificación.","","","","","—"],["VW26-122","VAG 1332/11","ASE46556000000","TAQUÍMETRO MEDIANO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332/11","ASE46556000000","Modulo 1 A1","","","","","","","—"],["VW26-123","VAG 1785","ASE47200600000","Kit de adaptadores para circuito frigorífico V.A.G 1785/110 R134a.","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1785","ASE47200600000","Modulo 1 C1","","","","","","","—"],["VW26-124","T10001","V03839037BE","Kit para montar/desmontar cazoleta/amortiguador","Avanzado Experto","V03839037BE","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10001","V03839037BE","Modulo 5 C","","","","","","","—"],["VW26-125","T10005","V03839037QS","TENAZA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10005","V03839037QS","Panel D","","","","","","","—"],["VW26-126","T10030","V03839037RM","ÚTIL COLOCAR COJINETE METALGOMA DEL GRUPO FINAL","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10030","V03839037RM","Modulo 3 A1","","","","","","","—"],["VW26-127","T10039","V03839037DS","SEPARAR REVESTIMIENTO DEL TECHO SOLAR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10039","V03839037DS","Panel D","","","","","","","—"],["VW26-128","T10053","V03839037CK","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10053","V03839037CK","Modulo 1 C1","","","","","","","—"],["VW26-129","T10058","V03839037HE","ADAPTADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10058","V03839037HE","Modulo 1 A3","","","","","","","—"],["VW26-130","T10064","V03839037RN","DISPOSITIVO MONTAJE RODAMIENTO RUEDA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10064","V03839037RN","Modulo 2 C2","","","","","","","—"],["VW26-131","T10079","V03839124DS","PERNO GUÍA ACCIONAMIENTO (02T)","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10079","V03839124DS","Modulo 10 A1","","","","","","","—"],["VW26-132","T10080","V03839037MG","ÚTIL COLOCAR LOS EJES EN LA PLACA DE COJINETES (02T)","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10080","V03839037MG","Modulo 1 D2","","","","","","","—"],["VW26-133","T10081","V03839037MH","ÚTIL SEPARAR LOS EJES DE LA PLACA DE COJINETES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10081","V03839037MH","Modulo 1 D2","","","","","","","—"],["VW26-134","T10082","V04025028NR","INSTALADOR DE RETÉN DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T10082","V03839037MJ","Modulo 3 B2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-135","T10083","V03839124EA","BASE COLOCAR LOS EJES EN LA PLACA DE COJINETES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10083","V03839124EA","Modulo 1 D2","","","","","","","—"],["VW26-136","T10084A","V03839124EB","BASE SEPARAR LOS EJES DE LA PLACA DE COJINETES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10084A","V03839124EB","Modulo 1 D1","","","","","","","—"],["VW26-137","T10085","V03839037MK","ÚTIL SEPARAR LOS EJES Y PLACA DE COJINETES DE CARCASA CAM.","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10085","V03839037MK","Modulo 1 D1","","","","","","","—"],["VW26-138","T10108","V03839124AS","SOPORTE CAJA DE CAMBIOS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10108","V03839124AS","Panel C","","","","","","","—"],["VW26-139","T10133/19","V03839037KE","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10133/19","V03839037KE","Modulo 5 A","","","","","","","—"],["VW26-140","T10133C","V03839124FD","SET DE HERRAMIENTAS PARA EXTRACCIÓN DE INYECTORES DE FSI","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10133C","V03839124FD","Modulo 5 A","","","","","","","—"],["VW26-141","T10134","V03839037RR","DISPOSITIVO DE MONTAJE DE RETEN Y DE RUEDA, GENERATRIZ EN CIGÜEÑAL","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10134","V03839037RR","Panel D","","","","","","","—"],["VW26-142","T10159B","V03839310DN","Herramienta de liberación","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10159B","V03839310DN","Panel D","","","","","","","—"],["VW26-143","T10162A","V03839124FT","Tubo masa de rueda trasera","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10162A","V03839124FT","Modulo 1 A3","","","","","","","—"],["VW26-144","T10187","V03839037EC","Extractor de rotulas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10187","V03839037EC","Modulo 10 A1","","","","","","","—"],["VW26-145","T10238","V03839124HL","ÚTIL PARA DESBLOQUEAR MÓDULO DEL PEDAL DE ACELERADOR (GUÍA IZQUIERDA)","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10238","V03839124HL","Panel D","","","","","","","—"],["VW26-146","T10249","V03839037H","HERRAMIENTA DE BLOQUEO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10249","V03839037H","Modulo 2 B2","","","","","","","—"],["VW26-147","T10354","V03839037PH","PRESIONADOR DE SELLOS DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10354","V03839037PH","Modulo 3 A2","","","","","","","—"],["VW26-148","T10355A","V03839124QF","CONTRASOPORTE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10355A","V03839124QF","Panel B","","","","","","","—"],["VW26-149","T10364A","V03839310PB","INSERTO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10364A","V03839310PB","Modulo 1 C3","","","","","","","—"],["VW26-150","T10377","V03839124KH","COLOCADOR DE O'RINGS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10377","V03839124KH","Modulo 3 C1","","","","","","","—"],["VW26-151","T10382","V03839037JL","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: T10382/3","","","","","Mismo POC; código distinto. Confirmar identificación.","","","","","—"],["VW26-152","T10384","V03839037LF","ADAPTADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10384","V03839037LF","Modulo 1 A1","","","","","","","—"],["VW26-153","T10395B","V03839310EF","JUEGO DE LLAVES","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10395B","V03839310EF","Modulo 5 B","","","","","","","—"],["VW26-154","T10456","V03839037TA","LLAVE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10456","V03839037TA","Modulo 1 A1","","","","","","","—"],["VW26-155","T10465","V03839037FK","EXTRACTOR CONECTOR MECATRÓNICA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10465","V03839037FK","Modulo 2 B3","","","","","","","—"],["VW26-156","T10479B","V03839310PC","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10479B","V03839310PC","Modulo 1 C1","","","","","","","—"],["VW26-157","T10485A","V03839310PF","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10485A","V03839310PF","Modulo 3 C2","","","","","","","—"],["VW26-158","T10486A","V03839037HB","Centradores","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10486A","V03839037HB","Modulo 1 A1","","","","","","","—"],["VW26-159","T10497B","V03839142AL","SOPORTE DE TRANSMISIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10497B","V03839142AL","V03839142AL num. Correcto de pieza T10497/4 MODULO 10 E1","","","","","","","—"],["VW26-160","T10508","V03839037LG","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10508","V03839037LG","Modulo 2 B3","","","","","","","—"],["VW26-161","T10520A","V03839310GG","EXTRACTOR PARA SEPARAR JUNTA HOMOCINÉTICA DE BUJE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10520A","V03839310GG","Panel D","","","","","","","—"],["VW26-162","T10527","V03839124PB","EXTRACTOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10527","V03839124PB","Modulo 3 A2","","","","","","","—"],["VW26-163","T20143","V03839202B","GANCHOS EXTRACTORES DE SELLOS DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T20143","V03839202B","Modulo 1 D3","","","","","","","—"],["VW26-164","T40008","V04025025SG","ÚTIL COLOCAR RETEN. PIEZA DE PRESION.","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40008","V04025025SG","Modulo 3 A1","","","","","","","—"],["VW26-165","T40064","V03839141BC","UTIL DE EXTRACCIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40064","V03839141BC","Modulo 2 B2","","","","","","","—"],["VW26-166","T40175","V03839141AD","EXTRACTOR / COLOCADOR DE BOMBA DE ACEITE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40175","V03839141AD","Modulo 1 A3","","","","","","","—"],["VW26-167","T40265","V03839111EL","TRABA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40265","V03839111EL","Modulo 3 B1","","","","","","","—"],["VW26-168","VW207C","V03839140BE","Punzón VW 207 C","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW207C","V03839140BE","Modulo 3 C2","","","","","","","—"],["VW26-169","VW222A","V03839140BF","CENTRADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW222A","V03839140BF","Modulo 1 A1","","","","","","","—"],["VW26-170","VW401A","V03839310NH","PLACA DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW401A","V03839310NH","Panel D","","","","","","","—"],["VW26-171","VW402A","V03839310NJ","PLACA DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW402A","V03839310NJ","Panel D","","","","","","","—"],["VW26-172","VW407","V03839140DP","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW407","V03839140DP","Modulo 1 C2","","","","","","","—"],["VW26-173","VW408A","V03839140DQ","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW408A","V03839140DQ","Panel D","","","","","","","—"],["VW26-174","VW412","V03839140DT","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW412","V03839140DT","Modulo 3 A2","","","","","","","—"],["VW26-175","VW415A","V03839140EA","TUBO DE PRESIÓN PARA DSG","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW415A","V03839140EA","Modulo 2 B2","","","","","","","—"],["VW26-176","VW422","V03839140EK","PRESIONADOR","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW422","V03839140EK","Modulo 10 B1","","","","","","","—"],["VW26-177","VW432","V03839140EP","ÚTIL DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW432","V03839140EP","Modulo 10 A1","","","","","","","—"],["VW26-178","VW433","V03839140EQ","PIEZA DE PRESIÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW433","V03839140EQ","Modulo 3 A2","","","","","","","—"],["VW26-179","VW522","V03839140FR","CASQUILLO DE APOYO PARA TREN DELANTERO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW522","V03839140FR","Modulo 3 B1","","","","","","","—"],["VW26-180","VW541/1A","V03839140GA","PALANCA","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW541/1A","V03839140GA","Panel B","","","","","","","—"],["VW26-181","VW541/5","V03839140GB","LEVA PALANCA VÁLVULAS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW541/5","V03839140GB","Panel B","","","","","","","—"],["VW26-182","VW681","V03839140GL","Palanca para desencajar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW681","V03839140GL","Modulo 1 D3","","","","","","","—"],["VW26-183","VW771","V03839140JF","EXTRACTOR MULTIPROPÓSITO","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW771","V03839140JF","Panel B","","","","","","","—"],["VW26-184","3033","V03839200C","UTIL DE ENGANCHE","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3033","V03839200C","Panel B","","","","","","","—"],["VW26-185","VAS 6213","ASE40310000000","BOMBA MANUAL DE VACIO","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6213","ASE40310000000","Modulo 2 B3","","Registrado y vigente.","","","","","Sí – vigente"],["VW26-186","VAS 6931A","ASE40610901000","ELEVADOR DE MOTORES Y CAJAS","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6931A","ASE40610901000","Taller","","","","","","","—"],["VW26-187","VAS 6100","ASE45600200000","Grúa de taller VAS 6100","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6100","ASE45600200000","Taller","","","","","","","—"],["VW26-188","VAS 6095A","ASE45600401000","SOPORTE MOTOR","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6095A","ASE45600401000","Taller","","","","","","","—"],["VW26-189","BALANZA","BALANZA","BALANZA DIGITAL","Avanzado Experto","NACIONAL","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","BALANZA","BALANZA","Modulo 2 A2","","","","","","","—"],["VW26-190","VAS 6654","ASE40616800000","Prensa Hidrulica","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – 36 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6654","ASE40616800000","Taller","","El respaldo dice Compra. Verificar certificado.","","","","","Sí – vigente"],["VW26-191","T40270","V03839111ES","Extraccion tornillos tapa de cilindro","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40270","V03839111ES","Modulo 10 C1","","","","","","","—"],["VW26-192","VAS 6964","ASE48555900000","PRENSA AROS DE PISTÓN","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6964","ASE48555900000","Modulo 10 A1","","","","","","","—"],["VW26-193","VAS 6262/2","ASE40135100000","Adaptador llenado aceite","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/2","ASE40135100000","Modulo 5 D","","","","","","","—"],["VW26-194","T40098","V03839141BL","Correa Poly V: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40098","V03839141BL","Modulo 1 B1","","","","","","","—"],["VW26-195","T40087","V03839141G","Correa Poly V: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40087","V03839141G","Modulo 1 A3","","","","","","","—"],["VW26-196","T40298A","V04025022RJ","Polea Cigüeñal: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40298A","V04025022RJ","Panel C","","","","","","","—"],["VW26-197","T40384","V03839141ND","Polea Cigüeñal: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40384","V03839141ND","Panel C","","","","","","","—"],["VW26-198","T40019","V03839141AS","Reten del cigüeñal lado polea: sustituir","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40019","V03839141AS","Modulo 10 C1","","","","","","","—"],["VW26-199","T40320B","V03839142AB","Reten del cigüeñal lado polea: sustituir","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40320B","V03839142AB","Modulo 3 C2","","","","","","","—"],["VW26-200","10-201","V03839111GS","Disco de arrastre: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-201","V03839111GS","Modulo 10 C1","","","","","","","—"],["VW26-201","T10122C","V03839310HQ","Reten del cigüeñal lado cambio: sustituir","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10122C","V03839310HQ","Modulo 10 D1","","","","","","","—"],["VW26-202","T10473","V03839124NF","Rueda generatriz: comprobar Tarjeta para verificar pista de rueda generatriz cigüeñal","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10473","V03839124NF","Modulo 2 B2","","","","","","","—"],["VW26-203","VW382","V03839140BQ","Pistones: medicion voladizo PMS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW382","V03839140BQ","Modulo 10 D1","","","","","","","—"],["VW26-204","VW385/17","V03839140AB","Pistones: medicion voladizo PMS","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW385/17","V03839140AB","Modulo 10 B1","","","","","","","—"],["VW26-205","VAS 6071","ASE46971100000","MICRÓMETRO","Avanzado Experto","VWAG","X","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6071","ASE46971100000","Modulo 2 B1","","Registrado y vigente.","","","","","Sí – vigente"],["VW26-206","T10361A","V03839124PA","Retenes para unidades inyectoras: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10361A","V03839124PA","Modulo 1 A2","","","","","","","—"],["VW26-207","T40245","V03839111CN","Cadena de accionamiento para bomba de alta presion","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40245","V03839111CN","Modulo 2 B2","","","","","","","—"],["VW26-208","3212","V03839303J","Bomba liquido refrigerante: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3212","V03839303J","Modulo 10 C1","","","","","","","—"],["VW26-209","VAS 6208","ASE45601500000","Bandeja recolectora de liquidos","Avanzado Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6208","ASE45601500000","Taller","","","","","","","—"],["VW26-210","T40292","V03839111SG","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40292","V03839111SG","Panel B","","","","","","","—"],["VW26-211","VAS 251 401","ASE25140100000","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 401","ASE25140100000","Modulo 3 C2","","","","","","","—"],["VW26-212","VAS 251 409","ASE25140900000","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 409","ASE25140900000","Modulo 3 C2","","","","","","","—"],["VW26-213","VAS 251 417","ASE25141700000","Bomba de alta presion: desmontar y montar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 417","ASE25141700000","Modulo 3 C2","","","","","","","—"],["VW26-214","T10491","V03839037JE","Sonda Lambda: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10491","V03839037JE","Modulo 2 B2","","","","","","","—"],["VW26-215","VAG 1332/12","ASE46591200000","Sensor NOX: montar y desmontar","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1332/12","ASE46591200000","Modulo10 C1","","","","","","","—"],["VW26-216","3150","V03839300DR","Termosensor para la recirculacion de gases de escape","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3150","V03839300DR","Modulo 1 A1","","","","","","","—"],["VW26-217","VAS 281 001","ASE28100100000","Soporte para caja de transmisiones","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 281 001","ASE28100100000","Modulo 10 A","","","","","","","—"],["VW26-218","VAG1763/8A","ASE40146501000","Medicion de compresion","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG1763/8A","ASE40146501000","Modulo 4 D","","","","","","","—"],["VW26-219","T10352/2","V03839124NL","Montar/Desmontar Arbol de levas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10352/2","V03839124NL","Modulo 1 A2","","","","","","","—"],["VW26-220","T10352/4","V03839310JB","extractor de variador arbol de levas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10352/4","V03839310JB","Modulo 10 A1","","","","","","","—"],["VW26-221","T10554","V03839310EM","Útil de retención del variador del árbol de levas","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10554","V03839310EM","Modulo 2 A2","","","","","","","—"],["VW26-222","T40267","V03839111FN","Inmovilización del elemento tensor","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40267","V03839111FN","Modulo1 A3","","","","","","","—"],["VW26-223","T40271","V03839111ET","Fijación de los piñones de cadena","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40271","V03839111ET","Modulo 10 A1","","","","","","","—"],["VW26-224","T10504","V03839037KA","Fijación del árbol de levas para las operaciones de comprobación y ajuste de los tiempos de distribución","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10504","V03839037KA","Modulo 10 B1","","","","","","","—"],["VW26-225","T10534","V03839124PG","Posicionamiento del pulsador de la palanca selectora en la posición de montaje","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10534","V03839124PG","Modulo 10 C1","","","","","","","—"],["VW26-226","VAS 5570","ASE40901600000","Testear presión de combustible G247","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5570","ASE40901600000","Modulo 1 E2","","","","","","","—"],["VW26-227","T10545","V03839310DF","Montaje y desmontaje de los eyectores de aceite","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10545","V03839310DF","Modulo 10 A1","","","","","","","—"],["VW26-228","10-222A/28-2","V03839111EA","Sustentar motor en posición para remover o colocar transmisión","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/28-2","V03839111EA","Modulo 10 A1","","","","","","","—"],["VW26-229","10-222A/28","V03839111BS","Sustentar motor en posición para remover o colocar transmisión","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/28","V03839111BS","Modulo 10 A1","","","","","","","—"],["VW26-230","VAS 294 019","ASE29401900000","Limpieza de tapa de cilintro y block","Avanzado Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 294 019","ASE29401900000","Modulo10 D1","","","","","","","—"],["VW26-231","VAS 6356","ASE40530000000","Módulo de medición","Avanzado Experto","VWAG","X","Sí","36 meses (ver PDF)","Sí – suspendida, p. 3","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAS 6356","ASE40530000060","Modulo 4 D1","","Mismo código VW, distinto POC. Actualizar referencia si corresponde. Mismo código VW, distinto POC. Actualizar referencia si corresponde. PDF suspende calibración. Base dice 36 meses; consultar VW antes de enviar.","","","","","Inactivo"],["VW26-232","2007","V03839200AD","PIEZA DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2007","V03839200AD","Modulo 3 A2","","","","","","","—"],["VW26-233","2040","V03839200AP","PRESIONADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2040","V03839200AP","Panel D","","","","","","","—"],["VW26-234","30-14","V03839111JH","EXTRACTOR DE RULEMANES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3014","V03839111JH","Modulo 1 C1","","","","","","","—"],["VW26-235","3176","V03839300EL","CENTRADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3176","V03839300EL","Modulo 2 B3","","","","","","","—"],["VW26-236","3240","V03839303FB","SEPARAR RETÉN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3240","V03839303FB","Modulo 3 A1","","","","","","","—"],["VW26-237","3241","V03839303C","CONJUNTO DE COJINETE Y CUBO DE RUEDA (SEPARAR Y COLOCAR)","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3241","V03839303C","Modulo 1 C1","","","","","","","—"],["VW26-238","3282","V03839300AE","SOPORTE CAMBIO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282","V03839300AE","Modulo 10 F1","","","","","","","—"],["VW26-239","3305","V04025027TJ","ÚTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","3305","V03839306D","Modulo 3 A1","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-240","3438","V03839037BH","COLOCaDOR DE RESORTE DE FRENO DE MANO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3438","V03839037BH","Modulo 3 B1","","","","","","","—"],["VW26-241","10-206","V03839111HC","MANDRIL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-206","V03839111HC","Modulo 1 C2","","","","","","","—"],["VW26-242","12-551","V03839111JE","MANDRIL DE CENTRAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","12-551","V03839111JE","Modulo 1 B1","","","","","","","—"],["VW26-243","30-205","V03839111JG","ÚTIL DE PRESIÓN PARA LOS COJINETES DE RODILLOS CÓNICOS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-205","V03839111JG","Modulo 3 A2","","","","","","","—"],["VW26-244","3282/29","V03839303EK","PERNO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/29","V03839303EK","Panel E","","","","","","","—"],["VW26-245","3282/31","V03839303CS","PLACA DE AJUSTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/31","V03839303CS","Panel B","","","","","","","—"],["VW26-246","3282/33","V04025027PQ","PLACA DE AJUSTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/33","V04025027PQ","Panel B","","","","","","","—"],["VW26-247","3282/39","V03839303DF","PLACA DE AJUSTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/39","V03839303DF","Panel B","","","","","","","—"],["VW26-248","30-211A","V03839111KK","EXTRACTOR DEL EJE PRIMARIO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","30-211A","V03839111KK","Panel D","","","","","","","—"],["VW26-249","VAS 6078","ASE46971900000","ALESOMETRO","Experto","VWAG","X","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6078","ASE46971900000","Modulo 2 B1","","Registrado y vigente.","","","","","Sí – 2 registros vigentes"],["VW26-250","VAS 251 605","ASE25160500000","TIRADOR INTERNO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 605","ASE25160500000","Modulo 10 D1","","","","","","","—"],["VW26-251","VAS 251 621","ASE25162100000","SOPORTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 251 621","ASE25162100000","Modulo 10 D1","","","","","","","—"],["VW26-252","VAG 1397B","ASE40110072000","VERIFICADOR DE TURBO","Experto","VWAG","","Sí","48 meses (1397A)","Sí – 48 m A; 36 m B, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAG 1397A","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW. Código o versión distinta de la base. Confirmar equivalencia con VW. A: 48 meses; B: 36 meses (PDF). Confirmar equivalencia al kit.","","","","","Sí – 1397A vigente"],["VW26-253","VAG 1687","ASE40110101000","COMPROBADOR PARA SISTEMAS SOBREALIMENTADOS","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1687","ASE40110101000","Modulo 4 A1","","Registrado y vigente.","","","","","Sí – vigente"],["VW26-254","VAG 1274B","ASE40110602000","COMPROBADOR DE SISTEMAS DE REFRIGERACIÓN","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1274B","ASE40110602000","Modulo 2 B3","","Recuperar certificado 0716-03-26.","","","","","Sí – vigente"],["VW26-255","VAS 6721","ASE40129800000","MEDICIÓN DE VACIO PÁRA SERVOFRENO","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6721","ASE40129800000","Modulo 5 A","","Registrado y vigente.","","","","","Sí – vigente"],["VW26-256","VAS 1978C","ASE40151003000","CAJA REPARACIÓN ELÉCTRICA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 1978C","ASE40151003000","Modulo 4 C1","","","","","","","—"],["VW26-257","VAG 1274/8","ASE40153300000","ADAPTADOR DEPOSITO REFRIGERANTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1274/8","ASE40153300000","Modulo 2 B3","","","","","","","—"],["VW26-258","VAG 1274/9","ASE40153400000","ADAPTADOR PARA VAS 1274","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1274/9","ASE40153400000","Modulo 2 B3","","","","","","","—"],["VW26-259","VAS 1978/35","ASE40157800000","PUNTAS DE REPARACIÓN ELÉCTRICA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 1978/35","ASE40157800000","Modulo 4 C1","","","","","","","—"],["VW26-260","VAG 1687/10","ASE40211101000","ADAPTADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1687/10","ASE40211101000","Modulo 4 A 1","","","","","","","—"],["VW26-261","VAS 5187","ASE40450001000","TESTEADOR DE BOMBAS","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 6","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5187","ASE40450001000","Modulo 5 B","","Registrado y vigente.","","","","","Sí – vigente"],["VW26-262","VAS 6096","ASE40451000000","CARGADOR PARA SISTEMAS DE REFRIGERACIÓN AGUA","Experto","VWAG","","Sí","36 meses","No expreso; kit marca Sí","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6096","ASE40451000000","Modulo 2 D2","","Mantener control; confirmar alcance con VW.","","","","","Sí – vigente"],["VW26-263","VAS 6330A","ASE40455001000","TESTER PARA RETORNO DE SIST.DE COMBUSTIBLE","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6330A","ASE40455001000","Modulo 4 B1 POC 0004886505","","El respaldo dice Compra. Verificar certificado.","","","","","Sí – VAS 6330 vigente"],["VW26-264","VAS 6262/4","ASE40910100000","ADAPTADOR DE LLENADO DE ACIETE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/4","ASE40910100000","Modulo 5 D","","","","","","","—"],["VW26-265","VAS 6262/6","ASE40910300000","ADAPTADOR DE LLENADO DE ACIETE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/6","ASE40910300000","Modulo 5 D","","","","","","","—"],["VW26-266","VAS 6262/7","ASE40910400000","ADAPTADOR DE LLENADO DE ACIETE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6262/7","ASE40910400000","Modulo10 C1","","","","","","","—"],["VW26-267","VAG 1869/2","ASE41110800000","PINZA DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1869/2","ASE41110800000","Panel C","","","","","","","—"],["VW26-268","VAG 1582A","ASE41114202000","EXTRACTOR DE RODAMIENTOS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAG 1582A","ASE41114201000","Modulo 1 B3","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-269","VAG 1582/3A","ASE41114902000","MANGUITO EXTRACTOR V","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1582/3A","ASE41114902000","Modulo 1 B3","","","","","","","—"],["VW26-270","VAG 1582/4A","ASE41115002000","HERRAMIENTA FOX","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VAG 1582/4A","ASE41115001000","Modulo 1 B3","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-271","VAG 1594E","ASE44105002000","JGO.CONECTORES AUXILIARES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1594E","ASE44105002000","Modulo 1 E1 VAS 1594 A VAS 1594 D","","","","","","","—"],["VW26-272","VAS 5056D","ASE44201804000","COMPROBADOR DE AIRBAG","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5056D","ASE44201804000","Modulo 4 B2","","","","","","","—"],["VW26-273","VAS 5232/1","ASE44202100000","Adaptador del airbag VAS 5232/1","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5232/1","ASE44202100000","Modulo 1 E2","","","","","","","—"],["VW26-274","VAS 5056/14","ASE44203400000","Adaptador de Airbag","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5056/14","ASE44203400000","Modulo 2 B3","","","","","","","—"],["VW26-275","VAS 6229","ASE44205000000","ADAPTADOR PARA AIRBAG","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6229","ASE44205000000","Modulo 1 E2","","","","","","","—"],["VW26-276","VAS 6282","ASE44205400000","ADAPTADOR PARA AIRBAG","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6282","ASE44205400000","Modulo 1 E2","","","","","","","—"],["VW26-277","VAS 6594","ASE46974000000","CALIBRE 300mm","Experto","VWAG","x","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6594","ASE46974000000","Modulo 2 C1","","Registrado y vigente.","","","","","Sí – CPM-01, vigente"],["VW26-278","T10007B","V03839310JQ","REFRACTÓMETRO","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 7; interna","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10007B","V03839310JQ","Modulo 5 A1","","Verificar versión y procedimiento WS024-26.","","","","","Sí – T10007, vigente (E)"],["VW26-279","T10029","V03839037RA","EXTRACTOR DE CABLES DE BUJÍA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10029","V03839037RA","Modulo 2 B3","","","","","","","—"],["VW26-280","T10055","V03839124BJ","EXTRACTOR DE INYECTORES DE TAPA DE CILINDROS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10055","V03839124BJ","Modulo 3 A1","","","","","","","—"],["VW26-281","T10093","V03839124EF","CENTRADORES DESPLAZAR PANEL FRONTAL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10093","V03839124EF","Panel D","","","","","","","—"],["VW26-282","T10101A","V03839124EL","JUEGO MAESTRO DE TUERCAS DE SEGURIDAD","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10101A","V03839124EL","Modulo 5 C","","","","","","","—"],["VW26-283","T10149","V03839124FG","SOPORTE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10149","V03839124FG","Panel B","","","","","","","—"],["VW26-284","T10176","V03839037NM","ÚTIL DE PRESIPON","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10176","V03839037NM","Modulo 3 B2","","","","","","","—"],["VW26-285","T10190","V03839124HT","JUEGO MAESTRO DE TUERCAS DE SEGURIDAD","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10190","V03839124HT","Modulo 5 C","","","","","","","—"],["VW26-286","T10205A","V03839037RT","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10205A","V03839037RT","Modulo 3 D1","","","","","","","—"],["VW26-287","T10208A","V03839310JD","ÚTIL DE ENCAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10208A","V03839310JD","Modulo 3 B1","","","","","","","—"],["VW26-288","T10254","V03839037M","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10254","V03839037M","Panel D","","","","","","","—"],["VW26-289","T10255","V03839037N","INMOVILIZAR EL ÁRBOL EQUILIBRADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10255","V03839037N","Modulo 3 A2","","","","","","","—"],["VW26-290","T10259","V03839037S","Útil de presión","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10259","V03839037S","Modulo 3 B2","","","","","","","—"],["VW26-291","T10260","V03839037T","ÚTIL DE PRESION","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10260","V03839037T","Modulo 3 B2","","","","","","","—"],["VW26-292","T10302","V03839124KF","COLOCADOR DE RETENES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10302","V03839124KF","Modulo 1 C1","","","","","","","—"],["VW26-293","T10303","V03839124LR","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10303","V03839124LR","Modulo 1 B2","","","","","","","—"],["VW26-294","T10313","V03839124MB","JUEGO MAESTRO DE TUERCAS DE SEGURIDAD","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10313","V03839124MB","Modulo 5 C","","","","","","","—"],["VW26-295","T10323","V03839124MF","UTIL DE APOYO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10323","V03839124MF","Panel B","","","","","","","—"],["VW26-296","T10356A","V03839037DC","UTIL DE APOYO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10356A","V03839037DC","Modulo 3 A2","","","","","","","—"],["VW26-297","T10360","V03839124JC","HERRAMIENTA 12mm","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10360","V03839124JC","Modulo 1 A1","","","","","","","—"],["VW26-298","T10369","V03839124CE","KIT EXTRACTOR escobillas limpiaparabrisas","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10369","V03839124CE","Modulo 5 A","","","","","","","—"],["VW26-299","T10373A","V03839310ES","EXTRACTOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10373A","V03839310ES","Modulo 3 C1","","","","","","","—"],["VW26-300","T10374","V03839124MQ","PLACA DE COTA FINAL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10374","V03839124MQ","Modulo 3 C1","","","","","","","—"],["VW26-301","T10376","V03839037PJ","UTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10376","V03839037PJ","Modulo 3 A2","","","","","","","—"],["VW26-302","T10406","V03839037BN","PERNOS GUIAS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10406","V03839037BN","Modulo 1 A3","","","","","","","—"],["VW26-303","T10407","V03839037BM","HERRAMIENTA DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10407","V03839037BM","Modulo 3 A1","","","","","","","—"],["VW26-304","T10415","V03839037CE","PUNTA PARA INYECTORES DIESEL","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10415","V03839037CE","Modulo 3 A1","","","","","","","—"],["VW26-305","T10420A","V03839310NQ","EXTRACTOR SELLO DE ACEITE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10420A","V03839310NQ","Modulo 10 A1","","","","","","","—"],["VW26-306","T10421","V03839037CD","REMOVEDOR DE SELLOS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10421","V03839037CD","Modulo 10 B1","","","","","","","—"],["VW26-307","T10430","V03839037SL","ÚTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10430","V03839037SL","Modulo 3 B2","","","","","","","—"],["VW26-308","T10435","V03839037SP","ÚTIL DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10435","V03839037SP","Modulo 5 C","","","","","","","—"],["VW26-309","T10466","V03839037FN","CENTRADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10466","V03839037FN","Modulo 5 C","","","","","","","—"],["VW26-310","T10531","V03839124NM","HERRAMIENTA DE MONTAJE","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10531","V03839124NM","Modulo 1 E1","","","","","","","—"],["VW26-311","T40012","V03839111NC","ADAPTADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40012","V03839111NC","Panel D","","","","","","","—"],["VW26-312","T40094B","V03839141QC","HERRAMIENTA DE MONTAJE DEL ÁRBOL DE LEVAS","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40094B","V03839141QC","Modulo 2 C1","","","","","","","—"],["VW26-313","T40100","V03839111BJ","REGLAS DE COMPARACIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40100","V03839111BJ","Modulo 3 C1","","","","","","","—"],["VW26-314","T40195","V03839111CS","EXTRACTOR DE RETENES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40195","V03839111CS","Modulo 3 A1","","","","","","","—"],["VW26-315","T40199","V03839141CD","Perno guía","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40199","V03839141CD","Modulo 1 A1","","","","","","","—"],["VW26-316","T50038","V04025028SL","Útil de presión","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","T50038","V03839900B","Modulo 3 B2","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-317","VW309A","V03839140BM","PLACA","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW309A","V03839140BM","Cuarto HHE","","","","","","","—"],["VW26-318","VW353","V03839140BP","RECEPCIÓN CAMBIO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW353","V03839140BP","Panel C","","","","","","","—"],["VW26-319","VW411","V03839140DS","UTIL DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW411","V03839140DS","Panel D","","","","","","","—"],["VW26-320","VW418A","V03839140EC","TUBO DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW418A","V03839140EC","Modulo 3 A2","","","","","","","—"],["VW26-321","VW423","V04025028FH","TUBO","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí (POC distinto)","VW423","V03839140EL","Modulo 10 B1","","Mismo código VW, distinto POC. Actualizar referencia si corresponde.","","","","","—"],["VW26-322","VW455","V03839140FC","PIEZA DE PRESIÓN","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW455","V03839140FC","Modulo 1 D4","","","","","","","—"],["VW26-323","VW472/2","V03839140HA","SEPARADORES","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW472/2","V03839140HA","Modulo 3 A2","","","","","","","—"],["VW26-324","VW510","V03839140AC","PRESIONADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW510","V03839140AC","Modulo 3 A2","","","","","","","—"],["VW26-325","VW511","V03839140FK","PRESIONADOR","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW511","V03839140FK","Modulo 1 C1","","","","","","","—"],["VW26-326","VAS 6418","ASE40403000000","LIMPIADOR ULTRASÓNICO DE INYECTORES","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6418","ASE40403000000","Modulo 5 D","","","","","","","—"],["VW26-327","VAS 6418/1","ASE40403100000","BANDEJA MODULO LIMPIADOR","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6418/1","ASE40403100000","Panel C","","","","","","","—"],["VW26-328","VAS 6418/3","ASE40403200000","BANDEJA DE REGISTRO DIESEL","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6418/3","ASE40403200000","Panel C","","","","","","","—"],["VW26-329","VAS 6550A","ASE40460001000","MEDIDOR DE PRESIÓN DE COMBUSTIBLE NAFTEROS","Experto","VWAG","X","Sí","36 meses","Sí – 36 m, pp. 5 y 7","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: VAS 6550A / VAG 1318","","","","","Ubicación y registro indican VAG 1318. Validar equivalencia con base final. Ubicación y registro indican VAG 1318. Validar equivalencia con base final. PDF incluye VAG 1318 y VAS 6550; validar modelo del kit.","","","","","Sí – VAG 1318 vigente"],["VW26-330","VAS 5190A","ASE43504001000","EXTRACTOR DE COMBUSTIBLE","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 5190A","ASE43504001000","Taller","","","","","","","—"],["VW26-331","VAS 6079","ASE46972000000","Reloj Comparador","Experto","VWAG","X","Sí","36 meses","Sí – familia, 36 m, p. 2","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6079","ASE46972000000","Modulo 1 C3","","Registrado y vigente.","","","","","Sí – vigente"],["VW26-332","VW387","V03839140A","SOPORTE UNIVERSAL PARA COMPARADOR","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VW387","V03839140A","Panel B","","","","","","","—"],["VW26-333","3145","V03839300AT","Útil de retención","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3145","V03839300AT","Modulo 10 D1","","","","","","","—"],["VW26-334","VAS 6362","ASE46702000000","Desmontaje/Montaje de Motor","Experto","VWAG","X","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6362","ASE46702000000","Panel B","","","","","","","—"],["VW26-335","T50069","V03839900EK","Desmontaje/Montaje de Motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T50069","V03839900EK","Modulo 10 B1","","","","","","","—"],["VW26-336","VAS 6095/1","ASE45605000000","Desmontaje/Montaje de Motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6095/1","ASE45605000000","CUERTO HHEE ARMADO EN CARRO","","","","","","","—"],["VW26-337","VAS 6095/1-14A","ASE45606401000","Desmontaje/Montaje de Motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6095/1-14A","ASE45606401000","TALLER","","","","","","","—"],["VW26-338","T10388","V03839037TG","Extraer soporte de motor lado Izquierdo","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10388","V03839037TG","Modulo 2 B3","","","","","","","—"],["VW26-339","10-222A/2","V03839141EH","Sustentar motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/2","V03839141EH","PANEL A","","","","","","","—"],["VW26-340","10-222A/3","V03839111FT","Sustentar motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/3","V03839111FT","Panel A","","","","","","","—"],["VW26-341","10-222A/32","V03839111EP","Sustentar motor","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","10-222A/32","V03839111EP","Modulo 10 B1","","","","","","","—"],["VW26-342","T40049","V03839111RF","Arbol equilibrador: montar desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40049","V03839111RF","Modulo 2 B3","","","","","","","—"],["VW26-343","T40237","V03839111CJ","Arbol equilibrador: montar desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40237","V03839111CJ","Modulo 2 B2","","","","","","","—"],["VW26-344","T40309","V03839141DR","Tapa de cilindro: desmontaje culata lado derecho","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40309","V03839141DR","Modulo 3 C1","","","","","","","—"],["VW26-345","VAG 1331A","ASE44025101070","Torquímetro (descripción del kit inconsistente)","Experto","VWAG","","Sí","36 meses","Sí – 36 m, p. 4","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1331A","ASE44025101070","modulo 2 A2","","Descripción de base incorrecta; corresponde a torquímetro. Versión anterior registrada.","","","","","Sí – TOR-02 vigente"],["VW26-346","T40310A","V04025029N","Cadena de arboles de levas: montar y desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Verificar","Sí: T40310","","","","","Código o versión distinta de la base. Confirmar equivalencia con VW.","","","","","—"],["VW26-347","T40316","V03839141DS","Cadena de arboles de levas: montar y desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40316","V03839141DS","Modulo 2 B2","","","","","","","—"],["VW26-348","T40313","V03839141EB","Tren intermediario de bancada lado derecho & izquierdo","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T40313","V03839141EB","Modulo 2 B3","","","","","","","—"],["VW26-349","2068A","V03839200BG","Tren intermediario de bancada lado derecho & izquierdo","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","2068A","V03839200BG","Modulo 1 A1","","","","","","","—"],["VW26-350","T10459","V03839124KJ","Tapa de cierre de embrague: montar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10459","V03839124KJ","Modulo 1 D4","","","","","","","—"],["VW26-351","3282/67","V03839303EJ","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","3282/67","V03839303EJ","Modulo 10 B1","","","","","","","—"],["VW26-352","T10038","V03839124CS","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10038","V03839124CS","Modulo 3 B1","","","","","","","—"],["VW26-353","T10179","V03839124FQ","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10179","V03839124FQ","Panel D","","","","","","","—"],["VW26-354","T10061","V03839037DJ","Caja de cambio: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10061","V03839037DJ","Modulo 1 A2","","","","","","","—"],["VW26-355","T10525","V03839124NS","Embrague doble: desmontar","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","T10525","V03839124NS","Modulo 1 C1","","","","","","","—"],["VW26-356","VAG 1310A","ASE40118500000","Tester para verificacion de presion de frenos","Experto","VWAG","","Sí","48 meses","Sí – 48 m, p. 5","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAG 1310A","ASE40118500000","Modulo 10 E1","","Verificar código VAG/VAS en los certificados.","","","","","Sí – figura VAS 1310A, vigente"],["VW26-357","VAS 6430/1A","ASE42321101000","Soporte básico para dispositivo de ajuste","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/1A","ASE42321101000","Cuarto HHEE","","","","","","","—"],["VW26-358","VAS 6430/8","ASE42321800000","base movil","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/8","ASE42321800000","OFICINA J.T. EQUIPO MOVIL DE GRAN PORTE","","","","","","","—"],["VW26-359","VAS 6430/3","ASE42321300000","Dispositivo de calibración ACC + DLA","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/3","ASE42321300000","OFICINA J.T. EQUIPO MOVIL DE GRAN PORTE","","","","","","","—"],["VW26-360","VAS 6430/4","ASE42321400000","Dispositivo de calibracion para asistente mantenimiento carril","Experto","Beissbarth","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6430/4","ASE42321400000","OFICINA J.T. EQUIPO MOVIL DE GRAN PORTE","","","","","","","—"],["VW26-361","VAS 611 007","ASE61100700000","Sistema de medición electrónico para ajuste de árbol de levas","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 611 007","ASE61100700000","Modulo 10 A","","","","","","","—"],["VW26-362","VAS 611 007/14","ASE61100800N00","Adaptador","Experto","VWAG","","No","","No cotejado individualmente","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 611 007/14","ASE61100800N00","Modulo 10 A1","","","","","","","—"],["VW26-363","VAS 6523A","ASE46974501000","Medidor coeficiente fricción","Experto","VWAG","","Sí","36 meses","Sí – familia, 36 m, p. 4","Kit Experto 2026 / revisión 18-12-2026","Vigente","Declarada","Sí","VAS 6523A","ASE46974501000","Modulo 5 A","","Registrado y vigente.","","","","","Sí – vigente"]]};


// ----- BaseSalta.gs -----
const BASE_SALTA_TSV_ = "N.º\tCódigo / N.º de Serie\tInstrumento de Prueba\tMarca\tRango\tModelo / Serie\tMedición\tTolerancias\tTipo de Control\tIntervalo de Calibración\tUnidad del Intervalo\tVerificación a través de\tGrupo de Envío\tLocación\tKit Experto\tTrazabilidad       (N-5)\tTrazabilidad       (N-4)\tTrazabilidad       (N-3)\tTrazabilidad       (N-2)\tTrazabilidad       (N-1)\tÚltima Calibración\tVencimiento Técnico\tFecha de Envío al LAB\tFecha Límite de Envío\tFecha Programada de Envío\tFecha Real de Envío\tEstado de Calibración\tEstado del Proceso\tÚltimo Certificado\tEnlace al Certificado\tActiva\tObservaciones\n1\tALIN-01\tALINEADORA DE RUEDAS\tBEISSBARTH\tSERIE QY0001789\tVAS6767\tArquitectura Geometrica. Según especificaciones del fabricante.\tSegún especificaciones del fabricante\t\t12\tMeses\tEnte autorizado\tA\t-\t\t30/4/2021\t16/5/2022\t10/5/2023\t5/6/2024\t17/2/2025\t17/2/2026\t17/02/2027\t17/01/2027\t16/03/2027\t\t\tVigente\tFinalizado\t\t\tSI\tINFORME N° 337, BOSCH , FECHA 17-2-26\n2\tBA-02\tBALANCEADORA\tBEISSBARTH\t320098530\tVAS74105IP\t Medicion: Desbalanceo (gr)\t100gr = +/- 10gr.                                                   60gr. = +/- 4gr.                                                                   20gr. = +/- 3gr.\t\t36\tMeses\tEnte autorizado\tA\t-\t\t30/4/2021\t16/5/2022\t10/5/2023\t5/6/2024\t17/2/2025\t17/2/2026\t17/02/2029\t17/01/2029\t16/03/2029\t\t\tVigente\tFinalizado\t\t\tSI\tINFORME N° 338, BOSCH , FECHA 17-2-26\n3\tCAL-01\tManómetro tipo Bourdon (Calibre de neumáticos)\tCIMPA\t0-200lbs/pulg2\tComodin\tPresion en lbs/pulg2 o bar\t-\t\t36\tMeses\tEnte autorizado\tC\t-\t\t10/6/2021\t5/9/2022\t28/11/2023\t15/11/2024\t15/11/2025\t9/3/2026\t09/03/2029\t09/02/2029\t08/04/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0568-03-26\n4\tDES-01\tDestornillador Dinamométrico\tTOHNICHI\t(100-500) cN.m\tVAG 1624\tTorque (Nm).\t4%\t\t36\tMeses\tEnte autorizado\tD\t-\t\t4/3/2020\t9/6/2021\t5/9/2022\t16/11/2023\t14/11/2024\t12/12/2025\t12/12/2028\t12/11/2028\t11/01/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 3249-12-25\n5\tTOR-01\tLlave Dinamométrica. VAG1332\tSTAHLWILLE\t(40-200) Nm\tManoskop 730/20 serie 612144613\tTorque (Nm).\t4%\t\t36\tMeses\tEnte autorizado\tA\t-\t\t9/7/2021\t5/9/2022\t9/3/2023\t22/1/2024\t19/3/2025\t17/4/2026\t17/04/2029\t17/03/2029\t16/05/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0879-04-26\n6\tTOR-02\tLlave Dinamométrica. VAG1331\tSTAHLWILLE\t(6-50) Nm\tManoskop 730/5 (730/20) serie 612142538\tTorque (Nm).\t4%\t\t36\tMeses\tEnte autorizado\tC\t-\t\t30/5/2019\t4/3/2020\t13/10/2021\t9/3/2023\t18/7/2024\t4/8/2026\t04/08/2029\t04/07/2029\t03/09/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 1859-08-26\n7\tTOR-03\tLlave Dinamométrica.\tWURTH\t(20-105) Nm\t071471 22 (TOR-03)\tTorque (Nm).\t-\t\t36\tMeses\tEnte autorizado\tD\t-\t\t9/7/2021\t5/9/2022\t5/9/2022\t16/11/2023\t14/11/2024\t12/12/2025\t12/12/2028\t12/11/2028\t11/01/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 3306-12-25\n8\tTOR-04\tLlave Dinamométrica. VAG 1783\tHAZET\t(2-10) Nm\t6280-1CT Serie 14-054335\tTorque (Nm).\t-\t\t36\tMeses\tEnte autorizado\tB\t-\t\t17/9/2018\t3/6/2019\t4/3/2020\t13/10/2021\t9/3/2023\t18/7/2024\t18/07/2027\t18/06/2027\t17/08/2027\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 1224-07-24\n9\tTOR-05\tLlave Dinamométrica. VAG 1783\tHAZET\t(2-10) Nm\t6280-1CT Serie 05-482255\tTorque (Nm).\t-\t\t36\tMeses\tEnte autorizado\tD\t-\t\t5/9/2019\t8/7/2021\t15/9/2022\t24/11/2023\t14/11/2024\t14/1/2026\t14/01/2029\t14/12/2028\t13/02/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°:0102-01-26\n10\tTOR-06\tLlave Dinamométrica. VAG1576\tSTAHLWILLE\t(80-400) Nm\tManoskop 730 Serie 213080521\tTorque (Nm).\t-\t\t36\tMeses\tEnte autorizado\tD\t-\t\t4/3/2020\t9/7/2021\t5/9/2022\t24/11/2023\t13/11/2024\t13/11/2025\t13/11/2028\t13/10/2028\t12/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0763-03-26\n11\tTOR-07\tLlave Dinamométrica. VAG1410\tSTAHLWILLE\t(4-20) Nm\tserie: 218204290\tTorque (Nm).\t4%\t\t36\tMeses\tEnte autorizado\tD\t-\t\t\t9/7/2021\t5/9/2022\t16/11/2023\t14/11/2024\t14/11/2025\t14/11/2028\t14/10/2028\t13/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0869-04-26\n12\tAS-BV01\tBOMBA MANUAL DE VACIO\tLTR Germany\t[ -1 : +3] bar\tVAS 6213\tPresion en hectopascales.\t +/- 48 mbar\t\t36\tMeses\tEnte autorizado\tD\t-\t\t3/8/2015\t8/8/2017\t5/9/2019\t20/10/2021\t22/11/2023\t14/11/2025\t14/11/2028\t14/10/2028\t13/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 3297-12-25\n13\tAS-CSR01\tCOMPROBADOR DE SISTEMAS DE REFRIGERACIÓN\tIMT\t\"Rango: [0 :1,6] bar\nResolución: 0,05 bar\"\tVAG 1274B\tPresión en hectopascales. \tTolerancia +/- 0.06bar\t\t36\tMeses\tEnte autorizado\tD\t-\t\t3/8/2015\t8/8/2017\t2/9/2019\t20/10/2021\t12/12/2023\t14/11/2025\t14/11/2028\t14/10/2028\t13/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 3301-12-25\n14\tAS-MB01\tPROBADOR DE TURBOCOMPRESOR\tVW\t[-0,6 - 3] bar\tVAG 1397 A\tPresion en hectopascales.\tTolerancia +/- 30 mbar\t\t48\tMeses\tEnte autorizado\tD\t-\t\t2/7/2015\t10/7/2017\t5/9/2019\t19/10/2021\t12/12/2023\t14/11/2025\t14/11/2029\t14/10/2029\t13/12/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 3293-12-25\n15\tAS-MB02\tProbador de sistema de carga de aire\tTECSIS\t0 - 2,5 bar\tVAG 1687\tPresion en hectopascales.\t Tolerancia +/-0,04bar\t\t36\tMeses\tEnte autorizado\tD\t-\t\t2/7/2015\t10/7/2017\t5/9/2019\t19/10/2021\t28/11/2023\t14/11/2025\t14/11/2028\t14/10/2028\t13/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 3300-12-25\n16\tAS-MB04\tTESTEADOR DE BOMBAS. Manómetro tipo Bourdon\tTECSIS\t\"[0 - 10] bar\nresolución 0,2 bar\"\tVAS 5187  Modelo EN837-1\tPresion en hectopascales.\tTolerancia +/- 0.1 bar\t\t36\tMeses\tEnte autorizado\tA\t-\t\t10/7/2017\t5/9/2019\t20/10/2021\t27/11/2023\t26/11/2025\t5/3/2026\t05/03/2029\t05/02/2029\t04/04/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0567-03-26\n17\tAS-MB05\tMEDIDOR DE PRESIÓN DE COMBUSTIBLE NAFTEROS\tPARKER\t0 - 60 bar\tVAS 6550 Modelo SCJN-060-01\tPresion en hectopascales. \tTolerancia +/- 0.3 bar\t\t36\tMeses\tINTI\tD\t-\t\t1/7/2015\t12/7/2017\t5/9/2019\t21/10/2021\t27/11/2023\t26/11/2025\t26/11/2028\t26/10/2028\t25/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0547-03-26\n18\tAS-MB06\tTESTER PARA RETORNO DE SIST.DE COMBUSTIBLE\tPARKER\t0 - 60 bar\tVAS 6330 Modelo SCJN-060-01\tPresion en hectopascales. \tTolerancia +/- 0.3 bar\t\t36\tMeses\tINTI\tC\t-\t\t1/7/2015\t10/7/2017\t5/9/2019\t21/10/2021\t28/11/2023\t4/8/2026\t04/08/2029\t04/07/2029\t03/09/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 1898-08-26\n19\tAS-MB07\tMED. COMPRESIÓN NAFTA-DIES Digital\tZylinder\t0 - 50 bar\tVAS 1763 06556093\tPresion en hectopascales. \tTolerancia +/- 0.5 mbar\t\t36\tMeses\tINTI\t\t-\t\t3/6/2019\t5/9/2019\t4/9/2020\t11/7/2021\t9/3/2023\t9/3/2023\t09/03/2026\t09/02/2026\t08/04/2026\t\t\tVencido\tNo iniciado\t\t\tNO\tCERTIFICADO N°: 0479-03-23 //// Informe Tecnico n° I0270724, informa que la HHEE tiene falla interna en componente: modulo de presion, no se puede reparar ni calibrar, se porcede a realizar Pedido POC n° 4795681 (29-07-24) para ser reemplazado. Herramienta dada de baja\n20\tAS-MB08\tMEDICIÓN DE VACIO PÁRA SERVOFRENO\tLTR Germany\t-1000 a 0 mbar\tVAS 6721 - KI 1,6\tPresion en hectopascales.\t Tolerancia 16 mbar\t\t36\tMeses\tINTI\tA\t-\t\t10/7/2017\t5/9/2019\t21/10/2021\t27/11/2023\t26/11/2025\t10/3/2026\t10/03/2029\t10/02/2029\t09/04/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0606-03-26\n21\tAS-MB09\tMEDIDOR DE PRESIÓN DE ACEITE\tTECSIS\t0 - 16 bar\tVAG 1342 Modelo EN837-1\tPresion en hectopascales. \tTolerancia +/- 0.16bar\t\t36\tMeses\tINTI\tA\t-\t\t10/7/2017\t5/9/2019\t19/10/2021\t27/11/2023\t26/11/2025\t9/3/2026\t09/03/2029\t09/02/2029\t08/04/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO N°: 0569-03-26\n22\tAS-MB10\tMedidor de presión de combustible.\tWURTH\t0 - 10 bar\tN/A\tPresión en hectopascales\t-\t\t36\tMeses\tINTI\t\t-\t\t8/8/2017\t19/2/2020\t19/5/2020\t5/9/2022\t\t5/9/2022\t05/09/2025\t05/08/2025\t04/10/2025\t\t\tVencido\tNo iniciado\t\t\tNO\tCERTIFICADO: 2047-09-22, DADO DE BAJA, SUSTITUIDO POR VAG6550\n23\tAS-MB11\tComparador Micrómetro Palpador. Medidor Centesimal\tVW\t0-5 mm\tVAS 6341\tDiferencia (mm). \tMax. 0.05mm\t\t36\tMeses\tINTI\tD\t-\t\t20/2/2020\t8/7/2021\t8/9/2022\t23/11/2023\t15/11/2024\t15/11/2025\t15/11/2028\t15/10/2028\t14/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO Nº I0120326 - INSTRUMENTO CON FALLA.\n24\tAS-MB12\tManometro\tSNAP-ON\t0 - 800 psi\tMT33C\tPresión en hectopascales\t-\t\t36\tMeses\tINTI\t\t-\t\t-\t5/6/2015\t8/8/2017\t2/9/2019\t\t2/9/2019\t02/09/2022\t02/08/2022\t01/10/2022\t\t\tVencido\tNo iniciado\t\t\tNO\tCERTIFICADO Nº1825-09-19 - DADO DE BAJA\n25\tAS-MB13\tCARGADOR PARA SISTEMAS DE REFRIGERACIÓN\tLTR Germany\t-1,0 a 0 bar\tVAS 6096 - KI 2,5\tPresión en hectopascales\t-\t\t36\tMeses\tINTI\tD\t-\t\t1/7/2015\t10/7/2017\t5/9/2019\t21/10/2021\t27/11/2023\t26/11/2025\t26/11/2028\t26/10/2028\t25/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO Nº I0630326 - INSTRUMENTO CON FALLA.\n26\tAS-MB14\tProbador para sensor de presión  VAS 6394\tVW\t0- 400 bar\tVAS 6394 +/- 2 bar\tPresión en  hectopascales\t-\t\t36\tMeses\tEnte autorizado\tC\t-\t\t21/9/2016\t12/9/2018\t3/7/2020\t7/9/2022\t\t9/10/2024\t09/10/2027\t09/09/2027\t08/11/2027\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO: 2141-09-22\n27\tAS-MD-01\tMultímetro Digital (VAG 1526E)\tGOSSEN METRAWATT\t0-100 b / 0-20\tVAG 1526 E\t-\t-\t\t36\tMeses\tEnte autorizado\tA\t-\t\t18/9/2018\t3/3/2020\t24/2/2021\t31/8/2022\t24/1/2024\t19/3/2025\t19/03/2028\t19/02/2028\t18/04/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO: 0705-03-25\n28\tAS-EPF01-A\tEQUIPO PARA FRENOS (CARGA Y PURGA)\tVW\t0-6 bar\tVAS 5234 +/- 0.09bar\tPresión en  hectopascales\t-\t\t36\tMeses\tEnte autorizado\tA\t-\t\t11/4/2017\t29/5/2019\t20/10/2021\t22/11/2023\t21/11/2025\t5/3/2026\t05/03/2029\t05/02/2029\t04/04/2029\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO: 0563-03-26\n29\tAS-EPF01-F\tEQUIPO PARA FRENOS (CARGA Y PURGA)\tVW\t0-6 bar\tVAS 5234 +/- 0.09bar\tPresión en  hectopascales\t-\t\t36\tMeses\tEnte autorizado\tD\t-\t\t7/4/2015\t11/4/2017\t29/5/2019\t19/10/2021\t22/11/2023\t21/11/2025\t21/11/2028\t21/10/2028\t20/12/2028\t\t\tVigente\tFinalizado\t\t\tSI\tCERTIFICADO: 0564-03-26\n30\tAF-01\tALINEADORA DE FARO\tTELME\tSERIE D131117\tNHD8000\tSegún especificaciones del fabricante.\t-\t\t36\tMeses\tEnte autorizado\tA\t-\t\t30/4/2021\t3/5/2022\t27/4/2023\t27/4/2024\t9/4/2025\t9/4/2025\t09/04/2028\t09/03/2028\t08/05/2028\t\t\tVigente\tFinalizado\t\t\tSI\tNHD8000-D131122\n31\tEL-01\tElevador 4 columnas\t\t4 Tn.\t\" Modelo RSM4TF000BBL\n SERIE:UWC16L0004\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n32\tEL-02\tElevador 4 columnas\t\t4 Tn.\t\"Modelo  RSM4TF000BBL\nSERIE:UWC16L0002\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n33\tEL-03\tElevador 2 columnas\t\t10 Tn.\t\"Modelo  SPOA10F800BWG\nSERIE:2OE17B0004\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n34\tEL-04\tElevador 2 columnas\t\t10 Tn.\t\"Modelo N°SPOA10F800BWG\nSERIE:2OE17B0002\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n35\tEL-05\tElevador 2 columnas\t\t10 Tn.\t\"Modelo SPOA10F800BWG\nSERIE:2OE17B0007\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n36\tEL-06\tElevador 2 columnas\t\t10 Tn.\t\"Modelo SPOA10F800BWG\nSERIE:2OE17B0008\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n37\tEL-07\tElevador 2 columnas\t\t10 Tn.\t\"Modelo SPOA10F800BWG\nSERIE:2OE17B0006\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n38\tEL-08\tElevador 2 columnas\t\t10 Tn.\t\"Modelo SPOA10F800BWG\nSERIE:2OE17B0001\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/1/2026\t28/01/2027\t28/12/2026\t27/02/2027\t\t\tVigente\tFinalizado\t\t\tSI\t Alta 03/06/2017\n39\tEL-09\tElevador 2 columnas\t\t10 Tn.\t\"Modelo SPOA10F800BWG\nSERIE:2OE17B0005\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t27/1/2020\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/01/2026\t28/12/2025\t27/02/2026\t\t\tVencido\tNo iniciado\t\t\tSI\t Alta 03/06/2017\n40\tEL-10\tElevador 2 columnas\t\t10 Tn.\t\"Modelo SPOA10F800BWG\nSERIE:2OE17B0003\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t27/1/2020\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/01/2026\t28/12/2025\t27/02/2026\t\t\tVencido\tNo iniciado\t\t\tSI\t Alta 03/06/2017\n41\tEL-11\tElevador 4 columnas\t\t4 Tn.\t\"Modelo  RSM4TF000BBL\n SERIE:UWC16L0003\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t27/1/2020\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/01/2026\t28/12/2025\t27/02/2026\t\t\tVencido\tNo iniciado\t\t\tSI\t Alta 03/06/2017\n42\tEL-12\tElevador 4 columnas\t\t4 Tn.\t\"Modelo RSM4TF000BBL\n SERIE:UWC16L0005\"\t\tCada 12 meses\tInspecciones técnicas\t12\tMeses\tEnte autorizado\tD\t-\t\t27/1/2020\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t28/01/2026\t28/12/2025\t27/02/2026\t\t\tVencido\tNo iniciado\t\t\tSI\t Alta 03/06/2017\n43\tEl-13-USI\tElevador 2 columnas\t\t\t\t\t\t\t\t\t\tD\t-\t\t27/1/2020\t9/1/2021\t10/2/2022\t29/1/2023\t26/1/2024\t28/1/2025\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t Alta 03/06/2017\n44\tVAS6150B \tComputadora ( 1 Equipo)\t-\t-\t4ETCA93384\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\t\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tNO\tEquipo dado de baja debido a disposicion de VW\n45\tVAS6150D\tComputadora ( 1 Equipo)\t-\t-\t6KTCA01722\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\tE\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t\"Se puede visualizar el estado de actualizacion de ODIS \nen el reporte de producto de servicio técnico y tambien en cada VAS 6150\"\n46\tVAS6150D\tComputadora ( 1 Equipo)\t-\t-\t6KTCA01758\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\tE\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t\"Se puede visualizar el estado de actualizacion de ODIS \nen el reporte de producto de servicio técnico y tambien en cada VAS 6151\"\n47\tVAS6150C \tComputadora ( 1 Equipo)\t-\t-\t2ETCA89432\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\tE\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t\"Se puede visualizar el estado de actualizacion de ODIS \nen el reporte de producto de servicio técnico y tambien en cada VAS 6152\"\n48\tVAS615E\tComputadora ( 1 Equipo)\t-\t-\tRHB03S2339 -getac-\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\tE\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t\"Se puede visualizar el estado de actualizacion de ODIS \nen el reporte de producto de servicio técnico y tambien en cada VAS 6153\"\n49\tVAS615C\tComputadora ( 1 Equipo)\t-\t-\t4ETCA92202\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\tE\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t\"Se puede visualizar el estado de actualizacion de ODIS \nen el reporte de producto de servicio técnico y tambien en cada VAS 6154\"\n50\tVAS615C\tComputadora ( 1 Equipo) - USI\t-\t-\t\t\tSegún indicacion de la marca.\tActualizacion de ODIS\tSegún indicacion de la marca.\t\tConcesionario\tE\t-\t\t\t\t\t\t\t\t\t\t\t\t\t\tNo iniciado\t\t\tSI\t\"Se puede visualizar el estado de actualizacion de ODIS \nen el reporte de producto de servicio técnico y tambien en cada VAS 6155\"\n51\tSF-01\tSECADOR FRIGORIFICO DE AIRE\tkaeser\tMax. Presion  16 bar.\t\"MODELO:TCH27\n SERIE:1741\"\t\tCADA 6000 HORAS\t\t6000\tHoras\tKAESER\tD\t-\t\t24/4/2018\t4/6/2019\t20/10/2020\t15/11/2022\t19/1/2024\t13/1/2025\t13/1/2026\t\t\t\t\tVencido\tNo iniciado\t\t\tSI\tCERTIFICADO O PARTE DE TRABAJO 73808825\n52\tCA-01\tCOMPRESOR DE AIRE\tkaeser\tMax. Presion  8 bar.\t\"MODELO:SM15\nSERIE:1762\"\t\tCada 3000 HORAS\tCAMBIO ACEITE DE MOTOR Y FILTRO DE AIRE\t3000\tHoras\tKAESER\tD\t-\t\t24/4/2018\t4/6/2019\t20/10/2020\t15/11/2022\t19/1/2024\t13/1/2025\t13/1/2026\t\t\t\t\tVencido\tNo iniciado\t\t\tSI\tCERTIFICADO O PARTE DE TRABAJO 73808825\n53\tEAA-01\tESTACIÓN DE A/A. (VAS 6415)\tBEISSBARTH\t-\tVAS 6415 - BWN-118\t\tcada 12 meses\tCAMBIO DE ACEITE Y FILTRO DE AIRE\t12\tMeses\tConcesionario\tE\t-\t\t15/1/2020\t5/10/2020\t20/10/2021\t3/11/2022\t21/9/2023\t21/9/2023\t21/09/2024\t21/08/2024\t20/10/2024\t\t\tVencido\tNo iniciado\t\t\tSI\t\n54\t-2\tMedidor de Presión (ibre)\tCIMPA\t0-200lbs/pulg2\tComodin\t\tCada 12 meses\tControl de presión utilizando Medidor ibrado -01\t12\tMeses\tConcesionario\tE\t-\t\t10/4/2019\t30/8/2020\t3/3/2021\t28/2/2022\t3/3/2023\t28/11/2023\t28/11/2024\t28/10/2024\t27/12/2024\t\t\tVencido\tNo iniciado\t\t\tSI\t\n55\t-3\tMedidor de Presión (ibre)\tCIMPA\t0-200lbs/pulg2\tComodin\t\tCada 12 meses\tControl de presión utilizando Medidor ibrado -01\t12\tMeses\tConcesionario\tE\t-\t\t10/4/2019\t30/8/2020\t9/9/2021\t20/9/2022\t29/4/2023\t28/11/2023\t28/11/2024\t28/10/2024\t27/12/2024\t\t\tVencido\tNo iniciado\t\t\tSI\t\n56\t-4\tMedidor de Presión (ibre)\tCIMPA\t0-200lbs/pulg2\tComodin\t\tCada 12 meses\tControl de presión utilizando Medidor ibrado -01\t12\tMeses\tConcesionario\tE\t-\t\t10/4/2019\t20/4/2020\t8/5/2021\t3/5/2022\t29/4/2023\t28/11/2023\t28/11/2024\t28/10/2024\t27/12/2024\t\t\tVencido\tNo iniciado\t\t\tSI\t\n57\t-5\tMedidor de Presión (ibre)\tCIMPA\t0-200lbs/pulg3\tComodin\t\tCada 12 meses\tControl de presión utilizando Medidor ibrado -02\t12\tMeses\tConcesionario\tE\t-\t\t10/4/2019\t20/4/2020\t26/4/2021\t25/4/2022\t29/4/2023\t28/11/2023\t28/11/2024\t28/10/2024\t27/12/2024\t\t\tVencido\tNo iniciado\t\t\tSI\t\n58\tHL-02\tHIDROLAVADORA\tBLUE-CLEAN\t-\t\t\tcada 6 meses\tCAMBIO DE ACEITE Y FILTRO DE ACEITE\t6\tMeses\tConcesionario\t\t-\t\t7/1/2021\t17/8/2021\t18/3/2022\t20/9/2022\t\t20/9/2022\t20/03/2023\t20/02/2023\t19/04/2023\t\t\tVencido\tNo iniciado\t\t\tNO\tDADA DE BAJA, SE REEMPLAZO POR LA HIDROLAVADORA HL-04\n59\tHL-03\tHIDROLAVADORA\tTURBION\t-\t\t\tcada 12 meses\tCAMBIO DE ACEITE Y FILTRO DE ACEITE\t12\tMeses\tConcesionario\t\t-\t\t15/10/2018\t31/8/2020\t10/10/2021\t1/10/2022\t15/1/2024\t15/1/2024\t15/01/2025\t15/12/2024\t14/02/2025\t\t\tVencido\tNo iniciado\t\t\tNO\tDADA DE BAJA, SE REEMPLAZO POR LA HIDROLAVADORA HL-05\n60\tHL-04\tHIDROLAVADORA\tBTA\t13 LITROS- 200 BARES\tDTX-13\t\tcada 12 meses\tCAMBIO DE ACEITE Y FILTRO DE ACEITE\t12\tMeses\tConcesionario\tE\t-\t\t\t\t\t\t\t13/7/2023\t13/07/2024\t13/06/2024\t12/08/2024\t\t\tVencido\tNo iniciado\t\t\tSI\tSE ADQUIRIO LA MISMA EL DIA 13-07-2023, Y SE PUSO EN FUNCIONAMIENTO 23-07-23.\n61\tHL-05\tHIDROLAVADORA\tBTA\t13 LITROS- 200 BARES\tDTX-13\t\tcada 12 meses\tCAMBIO DE ACEITE Y FILTRO DE ACEITE\t12\tMeses\tConcesionario\tE\t-\t\t\t\t\t\t\t29/4/2024\t29/04/2025\t29/03/2025\t28/05/2025\t\t\tVencido\tNo iniciado\t\t\tSI\tSE ADQUIRIO LA MISMA EL DIA 29-04-2024, Y SE PUSO EN FUNCIONAMIENTO 30-04-24.\n";


// ----- Catalogo.gs -----
/** Catálogo integrado V4. Una referencia por fila, vinculada al N.º interno del registro de controles. */
const KIT_V4_SHEET_='Kit Experto VW';
const KIT_V4_LOG_='Cambios Kit VW';
const KIT_V4_LOGHEAD_=['ID movimiento','Fecha','Usuario','ID referencia','Acción','Documento / motivo','Antes','Después'];
function sucursalKitV4_(){
 const b=PropertiesService.getScriptProperties().getProperty('BRANCH');
 if(!['Salta','Jujuy'].includes(b))throw Error('Configurá BRANCH como Salta o Jujuy.');return b;
}
function kitShV4_(name,headers,create){
 const ss=getSpreadsheet_();let sh=ss.getSheetByName(name);
 if(!sh&&create)sh=ss.insertSheet(name);
 if(!sh)return null;
 if(!sh.getLastRow()&&create){sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#183b4c').setFontColor('#ffffff');sh.setFrozenRows(1);}
 const h=sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
 if(h.some((x,i)=>norm_(x)!==norm_(headers[i])))throw Error('Revisá encabezados de '+name+'. No se sobrescribieron datos.');return sh;
}
function inicializarV4(){
 configSheetV4_();const branch=sucursalKitV4_();
 prepararAplicacion();
 // Se preservan las hojas y los datos existentes; solo se agregan los módulos faltantes.
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const sh=kitShV4_(KIT_V4_SHEET_,KIT_V4_HEADERS_,true);
  kitShV4_(KIT_V4_LOG_,KIT_V4_LOGHEAD_,true);
  if(sh.getLastRow()===1){const rows=KIT_V4_SEED_[branch];sh.getRange(2,1,rows.length,KIT_V4_HEADERS_.length).setNumberFormat('@').setValues(rows.map(row=>row.map(kitSafeV4_)));}
  SpreadsheetApp.flush();
 }finally{lock.releaseLock();}
 return 'V5 listo: '+branch+'. Inventario y hojas anteriores conservados. Catálogo inicial: 363 referencias, 26 marcadas por la base para calibración. Verificar vínculos.';
}
function kitSafeV4_(x){const s=String(x??'');return /^[=+\-@]/.test(s)?"'"+s:s;}
function kitObjV4_(r){
 const keys=['id','code','poc','name','level','provider','market','requires','period','pdf','source','requirementStatus','availability','declaration','localCode','localPoc','location','numbers','notes','updated','user','review','suggestions','documentary'];
 const o={};keys.forEach((k,i)=>o[k]=r[i]||'');return o;
}
function readKitV4_(){const sh=kitShV4_(KIT_V4_SHEET_,KIT_V4_HEADERS_,false);if(!sh)return {ready:false,rows:[]};return {ready:true,rows:sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,KIT_V4_HEADERS_.length).getDisplayValues().filter(r=>r[0]).map(kitObjV4_):[]};}
function kitTxtV4_(s,max=1000){const v=String(s??'').trim();if(v.length>max)throw Error('Texto demasiado largo (máx. '+max+').');return v;}
function kitFindV4_(sh,id){
 const n=sh.getLastRow()-1;if(n<1)throw Error('Catálogo vacío.');
 const rows=sh.getRange(2,1,n,KIT_V4_HEADERS_.length).getDisplayValues(),matches=rows.map((r,i)=>({r,i:i+2})).filter(x=>x.r[0]===id);
 if(matches.length!==1)throw Error('Referencia no encontrada o duplicada.');return matches[0];
}
function kitStampV4_(){return Utilities.formatDate(new Date(),CFG.TZ,'dd/MM/yyyy HH:mm:ss.SSS');}
function kitUserV4_(){return Session.getActiveUser().getEmail()||'Usuario no identificado';}
function kitSaveAuditV4_(sh,index,old,row,action,reason){
 const log=kitShV4_(KIT_V4_LOG_,KIT_V4_LOGHEAD_,false);if(!log)throw Error('Inicializá V4.');
 // Guardar auditoría primero: si falla la escritura, el error no aparece como cambio aplicado.
 const r=log.getLastRow()+1;
 const base=[Utilities.getUuid(),kitStampV4_(),kitUserV4_(),row[0],action+' · PENDIENTE',kitSafeV4_(reason),JSON.stringify(old),JSON.stringify(row)];
 log.getRange(r,1,1,base.length).setValues([base]);SpreadsheetApp.flush();
 try{sh.getRange(index,1,1,row.length).setNumberFormat('@').setValues([row.map(kitSafeV4_)]);SpreadsheetApp.flush();log.getRange(r,5).setValue(action+' · OK');}
 catch(e){log.getRange(r,5).setValue(action+' · ERROR, revisar');throw Error('No se confirmó el cambio. Revisá la auditoría. '+e.message);}
 return kitObjV4_(sh.getRange(index,1,1,row.length).getDisplayValues()[0]);
}
function guardarDisponibilidadV4(d){
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const sh=kitShV4_(KIT_V4_SHEET_,KIT_V4_HEADERS_,false);if(!sh)throw Error('Inicializá V4.');
  const old=kitFindV4_(sh,kitTxtV4_(d.id,100));if(old.r[19]!==String(d.updated||''))throw Error('Otra persona actualizó la referencia. Recargá.');
  const state=kitTxtV4_(d.availability,40),reason=kitTxtV4_(d.reason,1500);
  if(!['Declarada','Confirmada','No figura','Faltante','Pedida','Verificar'].includes(state))throw Error('Estado no válido.');
  if(!reason)throw Error('Indicá qué verificaste o el motivo del cambio.');
  const nums=[...new Set((Array.isArray(d.numbers)?d.numbers:[]).map(x=>String(x).trim()).filter(Boolean))];
  const inv=getSpreadsheet_().getSheetByName(CFG.SHEETS.inventario);validarEstructuraInventario_(inv);
  const rr=readObjects_(inv).filter(r=>r['Código / N.º de Serie']||r['Instrumento de Prueba']);
  const idMap=new Map();rr.forEach(x=>{let id=String(x['N.º']||'').trim();if(id){if(idMap.has(id))idMap.set(id,null);else idMap.set(id,x);}});
  nums.forEach(n=>{const t=idMap.get(n);if(!t)throw Error('N.º '+n+' inexistente o duplicado en inventario.');if(isInactive_(t['Activa']))throw Error('N.º '+n+' dado de baja. Conservá el antecedente, pero no lo vincules como activo.');});
  const r=old.r.slice();r[12]=state;r[14]=kitTxtV4_(d.localCode,160);r[15]=kitTxtV4_(d.localPoc,160);r[16]=kitTxtV4_(d.location,200);r[17]=nums.join(', ');r[18]=kitTxtV4_(d.notes,1800);r[19]=kitStampV4_();r[20]=kitUserV4_();
  if(state==='Confirmada'&&!r[14])throw Error('Identificá el código disponible antes de confirmar existencia.');
  r[21]=state==='Confirmada'?'':r[21];
  return kitSaveAuditV4_(sh,old.i,old.r,r,'Disponibilidad / vínculo',reason);
 }finally{lock.releaseLock();}
}
function guardarRequisitoV4(d){
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const sh=kitShV4_(KIT_V4_SHEET_,KIT_V4_HEADERS_,false);if(!sh)throw Error('Inicializá V4.');
  const isNew=!d.id,old=isNew?{r:[],i:sh.getLastRow()+1}:kitFindV4_(sh,kitTxtV4_(d.id,100));
  if(!isNew&&old.r[19]!==String(d.updated||''))throw Error('Otra persona actualizó la referencia. Recargá.');
  const doc=kitTxtV4_(d.document,400),reason=kitTxtV4_(d.reason,1000);
  const code=kitTxtV4_(d.code,180),name=kitTxtV4_(d.name,250),req=kitTxtV4_(d.requires,10),status=kitTxtV4_(d.requirementStatus,30);
  if(!doc||!reason||!code||!name||!['Sí','No','Revisar'].includes(req)||!['Vigente','Retirada'].includes(status))throw Error('Completá código, descripción, condición, estado, documento y motivo.');
  const r=isNew?new Array(KIT_V4_HEADERS_.length).fill(''):old.r.slice();
  if(isNew){r[0]='VW-'+Utilities.getUuid().slice(0,12).toUpperCase();r[12]='Verificar';}
  r[1]=code;r[2]=kitTxtV4_(d.poc,180);r[3]=name;r[7]=req;r[8]=kitTxtV4_(d.period,100);r[9]=kitTxtV4_(d.pdf,400);
  if(req==='Sí'&&!r[8])throw Error('Indicá el plazo oficial o “Por confirmar”.');
  r[10]=doc;r[11]=status;r[12]='Verificar';r[19]=kitStampV4_();r[20]=kitUserV4_();r[21]='Cambio de requisito: revisar disponibilidad y vínculo.';
  return kitSaveAuditV4_(sh,old.i,old.r,r,isNew?'Alta requisito':'Cambio requisito',doc+' · '+reason);
 }finally{lock.releaseLock();}
}
function historialKitV4(id){
 const sh=kitShV4_(KIT_V4_LOG_,KIT_V4_LOGHEAD_,false);if(!sh||sh.getLastRow()<2)return [];
 return sh.getRange(2,1,sh.getLastRow()-1,8).getDisplayValues().filter(r=>r[3]===String(id)).slice(-20).reverse().map(r=>({fecha:r[1],usuario:r[2],accion:r[4],motivo:r[5]}));
}
/** Registrar horómetro sin convertir a meses ni tocar las fechas históricas. */
function registrarLecturaHorasV4(d){
 const lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  const ss=getSpreadsheet_(),inv=ss.getSheetByName(CFG.SHEETS.inventario),ho=ss.getSheetByName(CFG.SHEETS.horas);
  validarEstructuraInventario_(inv);if(!ho)throw Error('Inicializá V4.');
  const id=String(d.numero||'').trim(),rows=readObjects_(inv),tools=rows.filter(x=>String(x['N.º']).trim()===id);
  if(tools.length!==1)throw Error('N.º de instrumento no identificado de forma única.');
  const t=tools[0],code=String(t['Código / N.º de Serie']);
  if(rows.filter(x=>norm_(x['Código / N.º de Serie'])===norm_(code)).length!==1)throw Error('Diferenciar código antes de registrar horómetro.');
  if(isInactive_(t['Activa'])||norm_(t['Unidad del Intervalo'])!=='horas')throw Error('El equipo no está activo con intervalo por horas.');
  const intervalo=Number(t['Intervalo de Calibración']),actual=Number(d.actual),anterior=Number(d.anterior),f=parseDate_(d.fecha);
  if(!String(d.actual??'').trim()||!String(d.anterior??'').trim()||!Number.isFinite(actual)||!Number.isFinite(anterior)||actual<0||anterior<0||actual<anterior||!Number.isFinite(intervalo)||intervalo<=0)throw Error('Revisá las lecturas e intervalo.');
  if(!f||f>startDay_(new Date()))throw Error('Fecha de lectura inválida.');
  const obs=kitTxtV4_(d.observaciones,700);if(!obs)throw Error('Indicá la evidencia de lectura / intervención.');
  const prev=readObjects_(ho).filter(r=>norm_(r['Código'])===norm_(code)).slice(-1)[0];
  if(prev&&parseDate_(prev['Fecha de Lectura'])>f)throw Error('La lectura es anterior a la última.');
  if(prev&&Number(prev['Horómetro Actual'])>actual)throw Error('El horómetro disminuyó. Validá el cambio de equipo o la corrección antes de registrar.');
  const trans=actual-anterior,rest=intervalo-trans;
  ho.appendRow([kitSafeV4_(code),f,actual,anterior,trans,rest,intervalo,rest<=0?'Vencido por horas':'Vigente por horas',kitUserV4_(),kitSafeV4_(obs)]);
  return 'Lectura registrada. '+rest+' horas restantes según registros. No se alteraron las fechas técnicas.';
 }finally{lock.releaseLock();}
}


// ----- WebV2.gs -----
// Carga del registro original y del catálogo. No se consulta ni se crea la hoja histórica del plan.
function getWorkspaceV2(){
  const data=getAppData();
  data.sucursal=sucursalKitV4_();
  const kit=readKitV4_();
  data.catalog=kit.rows;data.catalogReady=kit.ready;
  return data;
}


// ----- Api.gs -----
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

