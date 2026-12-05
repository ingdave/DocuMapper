# Evaluación: por qué este camino

[← Volver al plan](README.md)

**Fecha:** 4 de diciembre de 2026. El código revisado es `main` (`5da58d9`) más los cambios locales sin publicar.

## Diagnóstico del código actual

| # | Hallazgo | Dónde | Lo resuelve |
|---|---|---|---|
| 1 | Los documentos de todos los usuarios quedan en una carpeta común con nombres predecibles, como `Informe_supervision_DIC_Ana_Perez.docx`. Quien adivine un nombre lo descarga durante 15 minutos | [mappingController.js:88](../../src/controllers/mappingController.js#L88) | Fases 1 y 2 |
| 2 | La ruta de descarga no se valida: `..%2F..%2F.env` podría leer archivos internos, incluida la clave de ConvertAPI | [server.js:49](../../src/server.js#L49) | Fases 1 y 2 |
| 3 | Los ZIP aceptan cualquier lista de nombres | [mappingController.js:295](../../src/controllers/mappingController.js#L295) | Fases 1 y 2 |
| 4 | multer guarda la subida con el nombre que envía el navegador, que podría traer `../` | [server.js:35](../../src/server.js#L35) | Fase 1 |
| 5 | CORS abierto a cualquier origen | [server.js:17](../../src/server.js#L17) | Fase 1 |
| 6 | Sin cabeceras de seguridad: CSP, Referrer-Policy, X-Frame-Options, Cache-Control | [server.js](../../src/server.js) | Fase 4 |
| 7 | Sin límite de tamaño de archivo | [server.js:39](../../src/server.js#L39) | Fase 1 |
| 8 | Las plantillas solo se borran si la generación termina sin errores. El 4 de diciembre había 6 copias en `uploads/` | [mappingController.js:257](../../src/controllers/mappingController.js#L257) | Fases 1 y 2 |
| 9 | Los registros guardan valores de celdas y nombres de archivo con nombres de personas | [mappingController.js:205](../../src/controllers/mappingController.js#L205), [363](../../src/controllers/mappingController.js#L363), [376](../../src/controllers/mappingController.js#L376) y otras | Fase 1 |
| 10 | ConvertAPI guarda los archivos y conserva sus nombres (ver el punto 6) | [mappingController.js:378](../../src/controllers/mappingController.js#L378) | Fase 3 |
| 11 | jsDelivr y Google Fonts reciben la IP de quien abre la página, no el contenido | [index.html](../../public/index.html) | Fase 4 |
| 12 | El estado vive en memoria y se borra al recargar | [app.js:61](../../public/app.js#L61) | Fase 7 |

## Preguntas evaluadas

### 1. ¿Podemos remitir a las políticas de Render y ConvertAPI?

Sí, y conviene. La política enlaza la política de privacidad y el acuerdo de tratamiento de datos (DPA) de cada proveedor, y explica qué recibe cada uno y cuándo.

Pero enlazarlas no traslada la responsabilidad. La ley pide un acuerdo con quien recibe los datos, sobre todo si está fuera de Colombia. Ese punto quedó en los [pendientes legales](pendientes.md).

| Proveedor | Documentos |
|---|---|
| Render (alojamiento) | [Privacidad](https://render.com/privacy), [DPA](https://render.com/dpa) y [seguridad](https://render.com/security). En su DPA actúa como encargado; sus subencargados son AWS y Google Cloud |
| ConvertAPI (PDF) | [Política y términos de tratamiento (PDF)](https://www.convertapi.com/static/docs/compliance/CONVERTAPI_PRIVACY_POLICY_AND_DATA_PROCESSING_TERMS.pdf), [seguridad](https://www.convertapi.com/security) y [GDPR](https://www.convertapi.com/gdpr) |

### 2. ¿Guardar las descargas con un hash y descargarlas con el nombre asignado?

Sí, pero con un **identificador aleatorio**, no con un hash del nombre. El hash de un nombre lo puede calcular cualquiera que adivine ese nombre.

- El archivo se guarda con el identificador y se descarga con su nombre real gracias a `Content-Disposition`.
- Así el nombre de la persona tampoco aparece en la URL.
- Con la fase 2 esto deja de hacer falta, porque los documentos se crean y se descargan en el navegador.

### 3. Plantillas con 0 copias, haya o no errores

Sí. En la fase 1 se borran al leerlas, y al generar viajan en la misma petición y se borran en `finally`. Con la fase 2 nunca llegan al servidor.

### 4. Registros con datos personales en Render

- Render guarda todo lo que la app escribe en la consola. Según su [documentación](https://render.com/docs/logging), los conserva 7 días en el plan Hobby, 14 en Pro y 30 en Scale y Enterprise.
- No se puede apagar, pero se controla qué escribe la app.
- **Hashear no sirve:** nombres y cédulas se adivinan probando hasta que el hash coincide.
- **Cifrar tampoco:** exige una clave guardada en algún lado y deja los registros ilegibles.
- **Lo correcto:** no escribir datos personales. Solo conteos, tiempos, tipos de error y un identificador aleatorio por petición.

### 5. ¿Pueden generarse los documentos solo en el navegador?

Sí, para Word. SheetJS, PizZip y JSZip (que ya se usa para la vista previa) y docxtemplater funcionan en el navegador.

**Lo que se gana:**
- Los archivos no salen del equipo.
- Render solo entrega la página, así que recibe la IP y el navegador, pero no el contenido.
- Desaparecen las carpetas temporales, los enlaces de descarga y el registro de plantillas en memoria.

**Los riesgos:**
- **Memoria:** la plantilla real pesa 3,9 MB, así que 127 documentos suman unos 500 MB. Hay que probarlo y, si hace falta, armar el ZIP por partes o en flujo continuo.
- **PDF:** no se puede convertir con buena calidad dentro del navegador.

### 6. ConvertAPI: lo que hace hoy y cómo mejorarlo

**Lo que hace el SDK `convertapi` 1.15.0 que usa la app:**
- Sube cada documento a su almacenamiento con el nombre real del archivo (`buildFileParam` en `utils.js`).
- Fuerza `StoreFile: true`: en `task.js`, los valores por defecto se aplican después de los de la app, así que no se puede desactivar. El PDF queda en sus servidores hasta 3 horas según su [ayuda](https://help.convertapi.com/en/article/how-long-are-my-files-stored-a5ihko/), y la app nunca pide borrarlo.
- Según su [blog de seguridad](https://www.convertapi.com/blog/how-we-secure-your-data), ConvertAPI conserva metadatos como el nombre del archivo y la IP de origen.

**Opciones:**

| Opción | Terceros | Calidad | Costo |
|---|---|---|---|
| **a) API directa sin el SDK:** `StoreFile=false` (sin retención según ConvertAPI), nombres neutros, confirmación del usuario y el servidor sin guardar nada | ConvertAPI, con su política enlazada | Igual que hoy | Medio día |
| **b) LibreOffice en el propio servidor** | Solo Render | Buena | Más memoria y desplegar con Docker |
| **c) «Guardar como PDF» desde el navegador** | Ninguno | Aproximada | Un documento a la vez |

## ¿Cubre esto la Ley 1581 de 2012?

**Cubre** la autorización previa con casillas por finalidad, el aviso de privacidad, la política publicada, los derechos y plazos, la seguridad y la finalidad limitada.

**No cubre todavía** los seis puntos de [pendientes.md](pendientes.md).

**Sobre «garantizar» que no se comparten:**
- Lo que depende de DocuMapper se puede afirmar y comprobar: no se guardan los datos y, en Word, no llegan al servidor.
- Lo que hagan ConvertAPI, Render o el equipo del usuario no se puede garantizar. Por eso la política describe las medidas y las excepciones, y evita promesas absolutas.

## Fuentes consultadas

- **Render:**
  - [Registros](https://render.com/docs/logging)
  - [Envío de registros](https://render.com/docs/log-streams)
  - [Privacidad](https://render.com/privacy)
  - [DPA](https://render.com/dpa)
  - [Seguridad](https://render.com/security)
- **ConvertAPI:**
  - [Cuánto guardan los archivos](https://help.convertapi.com/en/article/how-long-are-my-files-stored-a5ihko/)
  - [Cómo protegen los datos](https://www.convertapi.com/blog/how-we-secure-your-data)
  - [Seguridad](https://www.convertapi.com/security)
  - [GDPR](https://www.convertapi.com/gdpr)
  - [Política y términos (PDF)](https://www.convertapi.com/static/docs/compliance/CONVERTAPI_PRIVACY_POLICY_AND_DATA_PROCESSING_TERMS.pdf)
- **Código:** `node_modules/convertapi/lib/task.js` y `utils.js`, versión 1.15.0.
