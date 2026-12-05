# Fase 1. Contención en producción

[← Volver al plan](README.md)

**Estado:** hecha (4 dic. 2026). Las tareas temporales se retiraron en la fase 2 · **Esfuerzo:** medio día · **Depende de:** fase 0

## Objetivo

Cerrar los riesgos del sitio publicado mientras llega la fase 2. Algunas tareas quedan para siempre; otras se borran cuando el procesamiento pase al navegador.

## Tareas permanentes

- [x] **1.1 Registros sin datos personales.**
  - Quitar los valores de celdas y los nombres de archivo de los mensajes de consola:
    - [mappingController.js](../../src/controllers/mappingController.js): líneas 205, 363, 376, 379, 385, 388, 394 y 402;
    - [wordController.js](../../src/controllers/wordController.js): líneas 44 y 58.
  - Dejar solo conteos, tiempos y tipos de error, con un identificador aleatorio por petición.
- [x] **1.2 Quitar CORS.** Borrar `app.use(cors())` en [server.js:17](../../src/server.js#L17) y la dependencia `cors`: la página y la API están en el mismo dominio.
- [x] **1.3 Subidas con nombre aleatorio.** multer guarda con un UUID y solo la extensión original, en lugar del nombre que envía el navegador ([server.js:35](../../src/server.js#L35)).
- [x] **1.4 Límite de tamaño y errores seguros.**
  - Máximo por archivo: 25 MB, por confirmar.
  - Un manejador de errores que responda en JSON, sin rutas ni detalles internos.

## Tareas temporales (se borran en la fase 2)

- [x] **1.5 Plantillas con 0 copias.**
  - `extractVariables` lee las etiquetas y borra la plantilla enseguida.
  - `generateDocuments` recibe la plantilla en la misma petición y la borra en `finally`, haya o no errores.
  - Se borran `templateStorage` y el reintento de `app.js`, que vuelve a subir la plantilla.
- [x] **1.6 Lotes con identificador aleatorio.**
  - Cada generación usa la carpeta `downloads/<marca de tiempo>-<UUID>/`.
  - La descarga pasa a ser `/api/download/:lote/:archivo`, y el nombre real va solo en `Content-Disposition`.
  - Los documentos se guardan como `0001.docx`, `0002.docx`…, y los nombres reales en `nombres.json` dentro del lote. Así la URL no lleva nombres de personas (decisión del 4 dic. 2026).
  - Los ZIP reciben solo `{ lote }` y empaquetan los documentos de ese lote, con sus nombres reales.
- [x] **1.7 Rutas validadas.** El formato del lote se valida, el nombre se reduce a su nombre base y la ruta final debe quedar dentro de la carpeta del lote.
- [x] **1.8 Limpieza completa.** Cada 5 minutos se borran los lotes con más de 15 minutos y cualquier subida con más de 5 minutos, como red de seguridad si un proceso se cae.

## Archivos

- [src/server.js](../../src/server.js)
- [src/controllers/wordController.js](../../src/controllers/wordController.js)
- [src/controllers/mappingController.js](../../src/controllers/mappingController.js)
- [public/app.js](../../public/app.js): generar, descargar y empaquetar.
- [test/app.test.js](../../test/app.test.js)

## Pruebas y criterios de terminado

- [x] Descargar con otro identificador de lote da 404.
- [x] Una ruta con `../` o `%2F` da 400.
- [x] Un ZIP con nombres de otro lote no incluye nada.
- [x] Después de leer etiquetas y de generar, `uploads/` queda vacío, también cuando la generación falla.
- [x] Ningún mensaje de consola contiene los valores de prueba («Ana», «Luis») ni nombres de archivo.
- [x] Un archivo de más de 25 MB recibe un error claro, en JSON.
- [x] La app completa funciona de punta a punta en el navegador. *Probado en Edge con un CSV; la lectura de .xlsx la cubren las pruebas automáticas.*

## Riesgos

- El servidor y `app.js` cambian juntos: hay que desplegarlos al mismo tiempo.

## Resultado

- Módulos nuevos: [src/registro.js](../../src/registro.js) (registros sin datos personales) y [src/almacen.js](../../src/almacen.js) (lotes, rutas validadas y limpieza).
- La limpieza solo borra lo que crea la app: carpetas de lote y subidas con nombre UUID. No toca otros archivos de `uploads/`.
- Además: la conversión a PDF ya envía a ConvertAPI nombres neutros (`0001.docx`), de a 4 documentos a la vez, y responde 503 si falta la clave.
- Pruebas: [test/app.test.js](../../test/app.test.js) (criterios de esta fase) y [test/almacen.test.js](../../test/almacen.test.js) (limpieza).
