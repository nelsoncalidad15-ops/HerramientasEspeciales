# Autosol Control Integral V5 · Minimalista
Piloto para Salta/Jujuy — 21/12/2026

Esta versión simplifica V4 y elimina el módulo de plan de cierre (la hoja histórica, si existe, se conserva). Recupera el motor original de Apps Script y añade el catálogo conectado, en vez de crear un motor de calibraciones nuevo. **No sustituir todavía el proyecto productivo.**

## Web publicada en GitHub Pages y API en Apps Script

- **Aplicación web (conectada a la planilla):** https://nelsoncalidad15-ops.github.io/HerramientasEspeciales/
- **Vista de muestra sin conexión:** https://nelsoncalidad15-ops.github.io/HerramientasEspeciales/demo.html
- **Endpoint de Apps Script configurado en `web/config.js`:** https://script.google.com/macros/s/AKfycbx3-9iO7NfWj0ljkf3zUL22FuxKp_Ro-jw5zFixsx6Rgun-r5lKFCEjgIJ73zsVZkSy/exec

La interfaz ya no se sirve desde `HtmlService` dentro de Apps Script (no requiere un archivo `Index.html` en Apps Script). GitHub Pages publica `/docs` desde `main` y se comunica por `POST` con `doPost` (`src/Api.gs`) usando una clave `API_ACCESS_KEY` que el usuario ingresa al conectar y que se conserva solo en memoria del navegador.

Para regenerar los archivos publicados y el paquete único de Apps Script después de cualquier cambio:

    python scripts/build_web.py
    node --test tests/api.test.cjs

Esto actualiza `docs/index.html`, `docs/demo.html`, `docs/api.js`, `docs/config.js`, `src/BaseSalta.gs`, `apps-script/Code.gs` y `apps-script/appsscript.json`. Publicar en GitHub no actualiza automáticamente Apps Script: hay que pegar `apps-script/Code.gs` (o subir `apps-script/` con `clasp`) y actualizar la implementación web.

La vista de muestra (`demo.html`) conserva la fecha de referencia 18/12/2026, carga 61 herramientas de Salta y 363 referencias y bloquea las escrituras; no está conectada a Sheets ni Drive.

## 1. Qué conservar y dónde se guarda

- Herramientas Especiales: las 32 columnas A:AF existentes (incluidos N-5…N-1, tipo, intervalo, fechas, proceso, certificado y observaciones).
- Historial de Calibraciones; Envíos; Detalle de Envíos; Certificados; Control de Horas; Historial de Intervalos; Configuración; Registro de Alertas; Auditoría de Cambios: se conservan las estructuras y funciones del script que Nelson suministró.
- Kit Experto VW: 363 referencias de la base oficial 2026. Las 26 marcadas en la pestaña Calibración están identificadas; el criterio PDF cotejado es independiente. Para el resto se informa que no se cotejó individualmente si corresponde.
- Cambios Kit VW: antes/después, fecha, usuario (si Google lo facilita), documento y motivo.
- Drive: certificados, sin reutilizar la carpeta productiva en las pruebas.

La relación catálogo-control usa el N.º único de cada equipo (uno o varios por referencia). No se duplica la calibración en el Kit. Los vínculos sugeridos de Salta son candidatos documentales, **no vínculos oficialmente confirmados**. La disponibilidad se sembró como declarada, no confirmada físicamente. Los cambios de requisitos quedan auditados y pasan el caso a revisión; no cambian por sí solos los intervalos del instrumento. Los cambios de tipo/intervalo real siguen pasando por el motor original (Historial de Intervalos y Auditoría de Cambios).

Grupo D: se mantienen TODOS los instrumentos del inventario, aun si no pertenecen al Kit. Grupo E: se muestra separado; no se da por exento automáticamente. Horómetro: registrar lecturas en Control de Horas y calcular horas restantes sin reemplazar las fechas registradas. Consultar y confirmar discrepancias como VAS 6356 (suspensión según PDF) y las variantes de equipo antes de enviar a calibrar.

## 2. Cómo preparar la nueva planilla (sin riesgo)

1. Crear una planilla NUEVA, Autosol – Control Integral – Salta PRUEBA.
2. Copiar a la nueva planilla la pestaña Herramientas Especiales **con la segunda estructura de 32 columnas**. IMPORTANTE: para preservar todo el historial, copiar también las otras pestañas existentes, en particular Historial de Calibraciones, Envíos, Detalle de Envíos, Certificados, Control de Horas, Historial de Intervalos, Configuración, Registro de Alertas y Auditoría de Cambios; no cambiar sus encabezados. Revisar los enlaces y fórmulas en la copia. No es necesario copiar archivos de Drive antiguos: los enlaces históricos se conservan; las NUEVAS pruebas usan otra carpeta.
3. Crear carpeta Drive NUEVA de certificados de prueba. No reutilizar la carpeta de producción.
4. Crear un proyecto Apps Script independiente NUEVO. No clonar/push sobre el ID del proyecto anterior.

Si solo se dispone de la tabla pegada, datos/Base_Salta.tsv contiene los 61 registros de la segunda estructura. IMPORTARLO como TSV, verificando fechas y encabezados. Este archivo NO contiene hojas históricas completas ni archivos PDF de certificados. Por eso es preferible copiar las pestañas reales.

## 3. VS Code — sincronización con Apps Script

Instalar Node.js. Abrir carpeta autosol_v5 en VS Code. Terminal:

    npm install -g @google/clasp
    clasp login

Habilitar la API de Apps Script en https://script.google.com/home/usersettings si corresponde. Crear el nuevo proyecto en https://script.google.com, copiar su ID de secuencia de comandos (Configuración del proyecto) y crear en la raíz local .clasp.json:

    {
      "scriptId": "ID_DEL_PROYECTO_NUEVO",
      "rootDir": "apps-script"
    }

Ejecutar:

    clasp status
    clasp push

Solo deben subirse los archivos bajo `apps-script` (`Code.gs` y `appsscript.json`, generados por `python scripts/build_web.py`). También puede pegarse directamente el contenido de `apps-script/Code.gs` como único archivo en el editor de Apps Script. No compartir `.clasp.json` ni credenciales en repositorios públicos. No usar `clasp pull` sobre archivos locales modificados sin respaldarlos.

## 4. Propiedades de la secuencia de comandos (Apps Script)

En Configuración del proyecto, agregar:

- MODE = PRUEBA
- BRANCH = Salta (o Jujuy, si se está creando SU planilla de prueba)
- AUTOSOL_SPREADSHEET_ID = ID de la NUEVA planilla
- DRIVE_FOLDER_ID = ID de la NUEVA carpeta de Drive
- ALERTS_ENABLED = NO
- API_ACCESS_KEY = clave secreta aleatoria de al menos 24 caracteres (la misma que se ingresa en "Conectar" en la web; nunca guardarla en el repositorio)

Ejecutar manualmente **inicializarV4** y autorizar. El motor verifica/crea hojas compatibles y agrega Kit Experto VW y Cambios Kit VW. No vuelve a sembrar el catálogo si ya existe. Si la planilla de prueba de Salta está vacía y se desea cargar la base inicial de 61 herramientas, ejecutar opcionalmente **inicializarBaseSalta** una vez (nunca sobrescribe un inventario que ya tenga filas). No usar la ID productiva conocida de Salta, que está bloqueada. Para probar se requiere una planilla de prueba real independiente.

En **Implementar > Administrar implementaciones** (o nueva implementación web), publicar la API ejecutando como propietario y con acceso externo para que GitHub Pages pueda enviar solicitudes `POST` (toda operación exige `API_ACCESS_KEY`). Si cambia la URL `/exec`, actualizar `web/config.js` y volver a ejecutar `python scripts/build_web.py`. Probar recepción/certificado, cambio de intervalo, reversión, vínculo de Kit, actualización de referencia y lectura por horas antes de pasar a producción. Usar un proyecto por sucursal en esta etapa; más adelante podrá integrarse un selector consolidado.

REVISIÓN DE ALERTAS: las funciones originales están conservadas, pero todos los envíos de correo pasan por un bloqueo. NO ejecutar los instaladores de alertas ni activar correos reales durante la prueba. Para una prueba controlada, configurar EMAIL_ALERTAS y EMAIL_CC con destinatarios de prueba autorizados y recién entonces ALERTS_ENABLED=SI. Verificar con el responsable antes de activar cronogramas. No se cambian los activadores del proyecto productivo.

## 5. Operación y alcance

Navegación: Inicio, Kit Experto, Calibraciones y Envíos; Historial, Certificados, Alertas y Auditoría/reversiones se agrupan en Registros. El plan histórico ya no se consulta ni se modifica. Desde una referencia, verificar disponibilidad y vincular N.º de instrumentos; desde Calibraciones acceder a ficha individual, registrar fecha, certificados, cambios técnicos, envío por grupo, recepción y auditoría. El Kit deriva el estado de los registros vinculados en tiempo de consulta, no modifica la columna O automáticamente. Los vínculos son explícitos y el histórico de cambios se guarda. En el registro de herramientas, las identidades duplicadas código+instrumento requieren desambiguación antes de usar funciones antiguas; los vínculos de catálogo sí identifican por N.º.

El motor heredado calcula fecha de vencimiento mensual, desplaza N-5…N-1 y conserva el historial. Se corrigió el alta sin fecha para no inventar vencimientos y se bloqueó el cálculo mensual de controles por horas o sin intervalo. El motor original aún sincroniza estados al consultar; las pantallas distinguen fallas informadas, estado por fecha y respaldo. Una fecha vigente no significa liberación técnica válida. Las reglas originales de alertas, documentos y reversión requieren verificación en una copia antes de pasar a producción. Las lecturas por horas son un nuevo registro explícito, no una calibración automática.

El catálogo se importó desde 03_Kit Experto_2026 (1) (1).xlsx, los inventarios de Kit Salta/Jujuy y el cruce documental previamente realizado. Los TSV son copias de inicialización; la hoja activa pasa a ser la fuente de verdad. El catálogo no incluye las imágenes pesadas del Excel: conserva identificadores, POC, proveedor, nivel, descripción, opción mercado, requisito/plazo, cruce PDF, disponibilidad, ubicación conocida y observaciones. Se conservan los documentos originales aparte para auditoría.

Pruebas realizadas: `node --test tests/api.test.cjs` (autenticación de `API_ACCESS_KEY`, enrutamiento de las 17 acciones permitidas, bloqueo de funciones internas, protección contra sobrescritura en `inicializarBaseSalta`, validación sintáctica de `apps-script/Code.gs`, `docs/index.html` y `docs/api.js`, y comportamiento del adaptador HTTP `POST`), datos 363/26 por sede y generación completa con `python scripts/build_web.py`. Todavía falta desplegar `apps-script/Code.gs` en Apps Script, configurar `API_ACCESS_KEY` y probar la conexión real de extremo a extremo contra la planilla y carpeta Drive de prueba. La vista `demo.html` no escribe datos reales; se reinicia al recargar.
