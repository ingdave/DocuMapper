# Fase 2. Procesamiento en el navegador

[← Volver al plan](README.md)

**Estado:** hecha, en revisión (4 dic. 2026) · **Esfuerzo:** 1 a 2 días · **Depende de:** fase 0 · **Decisión:** aprobada el 4 dic. 2026

## Objetivo

Que leer la hoja de cálculo, leer la plantilla, generar los documentos y armar el ZIP ocurran en el equipo del usuario. Para Word, el servidor no recibe ningún archivo.

Esto sostiene el papel acordado para DocuMapper: no recibe el contenido de los archivos, salvo en el PDF.

## Tareas

- [x] **2.1 Librerías desde el propio dominio.** SheetJS, PizZip y docxtemplater se sirven desde `node_modules` o una carpeta `public/vendor/`, no desde un CDN.
- [x] **2.2 Módulos de procesamiento** en `public/js/` como módulos ES, para usarlos en el navegador y probarlos con `node --test`:
  - [x] `hojas.js`: lee las hojas de cálculo. Pasa la lógica de [excelController.js](../../src/controllers/excelController.js): formatos, fechas, CSV y TSV, y la revisión de archivos dañados.
  - [x] `plantilla.js`: busca las etiquetas. Pasa la lógica de [wordController.js](../../src/controllers/wordController.js).
  - [x] `generar.js`: rellena cada documento, con el método alternativo, los formatos de número y el nombre de archivo. Pasa la lógica de [mappingController.js](../../src/controllers/mappingController.js).
- [x] **2.3 Una sola copia de la lógica.** `formatValue` y `buildFilename` hoy están duplicados entre [app.js](../../public/app.js) y el servidor; quedan solo en los módulos nuevos.
- [x] **2.4 Descargas desde el navegador.**
  - El ZIP se arma con JSZip y se descarga como archivo local.
  - Cada documento suelto se genera al hacer clic, en lugar de guardar todos en memoria.
- [x] **2.5 Prueba de memoria** con la plantilla real (3,9 MB × 127 filas). Si falla en un equipo normal, armar el ZIP en flujo continuo o en partes, por ejemplo de 50 en 50.
- [x] **2.6 Limpiar el servidor.**
  - Borrar `/api/excel/parse`, `/api/word/extract-variables`, `/api/mapping/generate`, `/api/mapping/download-all-docx` y `/api/download`.
  - Borrar las carpetas `uploads/` y `downloads/`, la limpieza periódica y las tareas temporales de la fase 1.
  - El servidor queda para entregar la página y, en la fase 3, convertir a PDF.
- [x] **2.7 Pruebas** de los módulos con `node --test`, usando los mismos casos que hoy prueban el servidor.
- [x] **2.8 README:** explicar que los archivos se procesan en el equipo del usuario.

## Archivos

- Nuevos: `public/js/hojas.js`, `public/js/plantilla.js`, `public/js/generar.js` y las pruebas de cada uno.
- Cambian: [public/app.js](../../public/app.js), [public/index.html](../../public/index.html) y [src/server.js](../../src/server.js).
- Se borran: [excelController.js](../../src/controllers/excelController.js), [wordController.js](../../src/controllers/wordController.js) y la parte Word de [mappingController.js](../../src/controllers/mappingController.js).

## Pruebas y criterios de terminado

- [x] Un lote completo se genera sin ninguna petición al servidor. Se comprueba en la pestaña «Red» del navegador.
- [x] Con los mismos archivos, los documentos generados son iguales a los del servidor actual: texto, fechas, montos y nombres.
- [x] Se aceptan los 8 formatos de hoja de cálculo, igual que hoy.
- [x] El lote de 127 documentos con la plantilla real se genera y descarga sin que el navegador se cierre.

## Riesgos

- **Memoria** con plantillas pesadas en equipos modestos o celulares (ver la tarea 2.5).
- **La primera carga pesa más**, porque el navegador descarga SheetJS y docxtemplater. Se puede cargar SheetJS solo al elegir el archivo.

## Resultado

**Cómo quedó:**
- Módulos en [public/js/](../../public/js/): `hojas.js`, `plantilla.js`, `generar.js` y `zip.js`. `app.js` pasó a ser un módulo ES y ya no tiene copias de `formatValue` ni `buildFilename`.
- Las librerías se sirven desde [public/vendor/](../../public/vendor/), generadas con `pnpm run vendor` ([scripts/vendor.mjs](../../scripts/vendor.mjs)). Un mapa de importación (`importmap`) en `index.html` las asocia a `xlsx`, `pizzip` y `docxtemplater`; en las pruebas, Node usa los mismos paquetes de `node_modules`. Una prueba avisa si las versiones copiadas no coinciden con las instaladas.
- SheetJS se descarga solo al elegir la hoja de cálculo.
- El servidor quedó con la página, `/api/health` y `/api/pdf`. Se borraron los tres controladores, `src/almacen.js`, la limpieza periódica y las dependencias `archiver` y `cors`. Las tareas temporales de la fase 1 desaparecieron con ellos; quedan las permanentes: registros sin datos, sin CORS, límite de 25 MB y errores en JSON.

**Cambios respecto al plan:**
- **ZIP sin JSZip.** `zip.js` arma un ZIP sin compresión (un `.docx` ya viene comprimido) a partir de Blobs. Cada documento se guarda como Blob al generarlo, y el ZIP es un Blob hecho de esas partes, así que el navegador no copia todo en memoria. Por eso no hizo falta generar cada documento al hacer clic (2.4) ni partir el ZIP (2.5).
- **PDF mientras llega la fase 3.** `/api/pdf` recibe un documento a la vez, con nombre neutro (`documento.docx`), lo convierte en una carpeta temporal que se borra en `finally` y responde el PDF. El navegador envía 4 a la vez y pide confirmación con un `confirm()` antes de enviar. Todavía usa el SDK de ConvertAPI: la fase 3 lo cambia por la API directa con `StoreFile=false` y un diálogo propio.
- **Sin vencimiento de 15 minutos.** Los documentos viven en la página hasta que se cierra o se empieza de nuevo.
- `uploads/` y `downloads/` ya no se usan. No se borraron porque `uploads/` tiene archivos del dueño; siguen en `.gitignore`.

**Pruebas:**
- `pnpm test`: 29 pruebas ([hojas](../../test/hojas.test.js), [generar](../../test/generar.test.js) y [servidor](../../test/app.test.js)).
- Equivalencia con el servidor anterior, con la plantilla real (3,9 MB, 21 etiquetas) y el listado real (127 filas × 31 columnas): la hoja sale igual y los 127 documentos tienen el mismo nombre y el mismo texto. El módulo tarda 5,8 s frente a 11,6 s del servidor y sus documentos pesan la mitad (503 MB frente a 988 MB), porque conserva comprimidas las imágenes de la plantilla.
- En Edge sin interfaz, con los archivos reales cargados por los botones: 127 documentos en 4,6 s, ZIP de 503 MB en 2,6 s, pico de memoria de JavaScript de 61 MB, ningún error en la consola y **ninguna petición a `/api`** durante el flujo. Las únicas peticiones a otros dominios son las fuentes y la vista previa (jsDelivr y Google Fonts), que resuelve la fase 4.
