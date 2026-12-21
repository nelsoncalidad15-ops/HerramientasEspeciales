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
