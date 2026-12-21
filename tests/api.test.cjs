const {test} = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const key = 'test-only-access-key-not-for-deployment';
const actions = ['getWorkspaceV2','getAppData','listarOperacionesHerramienta','historialKitV4',
  'registrarHerramienta','actualizarDatosHerramienta','registrarCalibracion','subirCertificado',
  'crearEnvio','actualizarEnvio','revertirOperacionHerramienta','revertirCampaniaCompleta',
  'quitarHerramientaDeCampania','guardarDisponibilidadV4','guardarRequisitoV4',
  'registrarLecturaHorasV4','enviarAlertasManuales'];
function backend(configuredKey=key) {
  const calls=[];
  const context={PropertiesService:{getScriptProperties:()=>({getProperty:()=>configuredKey})},
    ContentService:{MimeType:{JSON:'json'},createTextOutput:body=>({setMimeType:()=>JSON.parse(body)})}};
  for(const action of actions) context[action]=(...args)=>{calls.push({action,args});return {saved:true};};
  vm.createContext(context);
  vm.runInContext(fs.readFileSync('src/Api.gs','utf8'),context);
  return {context,calls,post:body=>context.doPost({postData:{contents:JSON.stringify(body)}})};
}
test('API rejects missing/wrong/unconfigured key without accessing data',()=>{
  for(const supplied of [undefined,'incorrect']) {
    const api=backend();
    assert.equal(api.post({action:'getWorkspaceV2',args:[],key:supplied}).code,'AUTH');
    assert.equal(api.calls.length,0);
  }
  assert.equal(backend('').post({key,action:'getWorkspaceV2',args:[]}).code,'AUTH');
});
test('API routes every supported operation and preserves arguments',()=>{
  for(const action of actions) {
    const api=backend();
    assert.equal(api.post({key,action,args:[{numero:'17',name:'Prueba ñ'}]}).ok,true);
    assert.equal(api.calls[0].action,action);
    assert.equal(api.calls[0].args[0].numero,'17');
  }
});
test('API blocks internal functions, inherited object names and malformed requests',()=>{
  const api=backend();
  for(const action of ['inicializarBaseSalta','getSpreadsheet_','constructor','toString','__proto__'])
    assert.equal(api.post({key,action,args:[]}).ok,false);
  assert.equal(api.post({key,action:'crearEnvio',args:{}}).ok,false);
  assert.equal(api.context.doPost({postData:{contents:'{invalid'}}).ok,false);
  assert.equal(api.calls.length,0);
});
test('existing inventory is never overwritten by the seed importer',()=>{
  const api=backend();let writes=0,released=false;
  Object.assign(api.context,{
    sucursalKitV4_:()=> 'Salta', inicializarV4:()=>{}, validarEstructuraInventario_:()=>{},
    CFG:{SHEETS:{inventario:'inventory'}},
    LockService:{getScriptLock:()=>({waitLock:()=>{},releaseLock:()=>released=true})},
    getSpreadsheet_:()=>({getSheetByName:()=>({getLastRow:()=>2,getRange:()=>{writes++;}})})
  });
  assert.throws(()=>api.context.inicializarBaseSalta(),/ya contiene datos/);
  assert.equal(writes,0);assert.equal(released,true);
});
test('static production scripts and single backend parse, without an Index HTML dependency',()=>{
  const code=fs.readFileSync('apps-script/Code.gs','utf8');
  new vm.Script(code);
  assert.ok(!code.includes("createHtmlOutputFromFile('Index')"));
  const html=fs.readFileSync('docs/index.html','utf8');
  assert.ok(!html.includes('google.script.run'));
  for(const match of html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)) new vm.Script(match[1]);
  new vm.Script(fs.readFileSync('docs/api.js','utf8'));
});
test('HTTP adapter uses POST without storing a key and never retries uncertain writes',async()=>{
  const listeners={};let sent=[];
  const elements={connectionForm:{addEventListener:(name,fn)=>listeners[name]=fn},
    accessKey:{value:key},connectButton:{},connectionStatus:{}};
  const window={AUTOSOL_CONFIG:{apiUrl:'https://example.invalid/exec'},
    addEventListener:(name,fn)=>listeners[name]=fn,refresh:()=>{},toast:()=>{}};
  const context={window,document:{getElementById:id=>elements[id]},AbortController,setTimeout,clearTimeout,
    fetch:async(url,options)=>{sent.push(options);return {ok:true,json:async()=>({ok:true,data:{inventory:[],sucursal:'Salta'}})};}};
  vm.runInNewContext(fs.readFileSync('web/api.js','utf8'),context);
  listeners.DOMContentLoaded();await listeners.submit({preventDefault(){}});
  assert.equal(sent.length,1);assert.equal(elements.accessKey.value,'');
  assert.equal(sent[0].method,'POST');
  assert.equal(JSON.parse(sent[0].body).key,key);
  context.fetch=async()=>{sent.push('failed');throw Error('lost connection');};
  const error=await new Promise(resolve=>window.autosol.run.withFailureHandler(resolve).crearEnvio({}));
  assert.match(error.message,/podría haber aplicado/);
  assert.equal(sent.length,2);
});
