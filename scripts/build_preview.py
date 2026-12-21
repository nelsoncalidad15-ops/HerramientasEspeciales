"""Build the read-only GitHub Pages preview from the repository snapshots."""
import csv
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
with (ROOT / 'datos/Base_Salta.tsv').open(encoding='utf-8-sig', newline='') as f:
    rows = list(csv.reader(f, delimiter='\t'))
headers = rows.pop(0)
fields = {'numero':0,'codigo':1,'instrumento':2,'marca':3,'rango':4,'modelo':5,
          'medicion':6,'tolerancias':7,'control':8,'intervalo':9,'unidad':10,
          'verificacion':11,'grupo':12,'locacion':13,'kitExperto':14,'ultima':20,
          'vencimiento':21,'envioLab':22,'limite':23,'estadoCal':26,
          'estadoProceso':27,'activa':30,'observaciones':31}
inventory = []
for row in rows:
    if not any(row):
        continue
    assert len(row) == 32, f'Unexpected inventory columns: {len(row)}'
    item = {key: row[col] for key, col in fields.items()}
    for key in ('ultima', 'vencimiento', 'envioLab', 'limite'):
        value = item[key]
        if '/' in value:
            day, month, year = value.split('/')
            item[key] = f'{year}-{int(month):02}-{int(day):02}'
    item['raw'] = dict(zip(headers, row))
    inventory.append(item)
keys = 'id code poc name level provider market requires period pdf source requirementStatus availability declaration localCode localPoc location numbers notes updated user review suggestions documentary'.split()
with (ROOT / 'datos/Kit_Experto_Salta.tsv').open(encoding='utf-8-sig', newline='') as f:
    catalog_rows = list(csv.reader(f, delimiter='\t'))[1:]
catalog = [dict(zip(keys, row)) for row in catalog_rows if any(row)]
data = dict(inventory=inventory, catalog=catalog, catalogReady=True, sucursal='Salta',
            history=[], shipments=[], details=[], certificates=[], alerts=[], hours=[],
            counts={}, groups=list('ABCDE'))
assert len(inventory) == 61 and len(catalog) == 363
payload = json.dumps(data, ensure_ascii=False).replace('<', '\\u003c')
bridge = '''<script>
window.AUTOSOL_DEMO=true;
(() => {
 const snapshot=PAYLOAD;
 function runner(success=()=>{}, failure=e=>alert(e.message)) {
  return new Proxy({}, {get(_, name) {
   if(name==='withSuccessHandler') return fn=>runner(fn,failure);
   if(name==='withFailureHandler') return fn=>runner(success,fn);
   return ()=>setTimeout(()=>{
    if(name==='getWorkspaceV2'||name==='getAppData') success(JSON.parse(JSON.stringify(snapshot)));
    else if(name==='listarOperacionesReversibles'||name==='getKitHistoryV4') success([]);
    else failure(new Error('Vista de consulta: esta acción requiere la conexión con Apps Script. No se guardó ningún cambio.'));
   },0);
  }});
 }
 window.google={script:{run:runner()}};
})();
</script>'''.replace('PAYLOAD', payload)
html = (ROOT / 'src/Index.html').read_text(encoding='utf-8')
html = html.replace('<script>', bridge + '\n<script>', 1)
html = html.replace('Demostración · Salta, 18/12/2026. No guarda en Sheets ni Drive. No incluye certificados ni historiales reales.',
                    'Vista de consulta · Datos de Salta del repositorio, referencia 18/12/2026. No guarda cambios. Historiales y certificados no incluidos. Conexión con Apps Script pendiente.')
out = ROOT / 'docs'
out.mkdir(exist_ok=True)
(out / 'index.html').write_text(html, encoding='utf-8')
(out / '.nojekyll').write_text('', encoding='utf-8')
print(f'Preview: {len(inventory)} tools, {len(catalog)} catalog entries')
