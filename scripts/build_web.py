"""Generate a static website and a single Apps Script Code.gs."""
import json
import runpy
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
runpy.run_path(str(ROOT / 'scripts/build_preview.py'))
out = ROOT / 'docs'
html = (ROOT / 'src/Index.html').read_text(encoding='utf-8')
html = html.replace('google.script.run', 'autosol.run')
html = html.replace('<script>', '<script src="config.js"></script>\n<script src="api.js"></script>\n<script>', 1)
panel = '''<section class="panel" aria-label="Conexión con la planilla">
<h3>Conectar con la planilla</h3>
<p id="connectionStatus" role="status">Ingresá la clave de acceso para consultar y guardar datos. También podés <a href="demo.html">ver la base de muestra sin conexión</a>.</p>
<form id="connectionForm" class="toolbar"><label for="accessKey">Clave de acceso</label>
<input id="accessKey" type="password" autocomplete="off" required minlength="24">
<button id="connectButton" class="primary" type="submit">Conectar</button></form></section>'''
html = html.replace('<main>', '<main>' + panel, 1)
(out / 'index.html').write_text(html, encoding='utf-8')
for file in ('api.js','config.js'):
    (out / file).write_text((ROOT / 'web' / file).read_text(encoding='utf-8'), encoding='utf-8')
seed = 'const BASE_SALTA_TSV_ = ' + json.dumps((ROOT / 'datos/Base_Salta.tsv').read_text(encoding='utf-8'), ensure_ascii=False) + ';\n'
(ROOT / 'src/BaseSalta.gs').write_text(seed, encoding='utf-8')
bundle = '// Generado por scripts/build_web.py. Pegar como único Code.gs en Apps Script.\n'
for file in ('Code.gs','KitBase.gs','BaseSalta.gs','Catalogo.gs','WebV2.gs','Api.gs'):
    bundle += '\n// ----- ' + file + ' -----\n' + (ROOT / 'src' / file).read_text(encoding='utf-8') + '\n'
target = ROOT / 'apps-script'
target.mkdir(exist_ok=True)
(target / 'Code.gs').write_text(bundle, encoding='utf-8')
(target / 'appsscript.json').write_text((ROOT / 'src/appsscript.json').read_text(encoding='utf-8'), encoding='utf-8')
print('Built docs/index.html and apps-script/Code.gs')
