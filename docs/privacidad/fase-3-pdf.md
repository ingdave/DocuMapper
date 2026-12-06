# Fase 3. PDF sin retención

[← Volver al plan](README.md)

**Estado:** hecha, en revisión (4 dic. 2026) · **Esfuerzo:** medio día · **Depende de:** fase 2 · **Decisión:** opción a, aprobada el 4 dic. 2026

## Objetivo

Que pedir PDF sea el único caso en que los documentos salen del equipo, y que ocurra con el mínimo de datos y sin dejar copias:

- con confirmación del usuario antes de cada envío;
- sin nombres reales;
- sin que nuestro servidor guarde nada;
- con ConvertAPI en su modo sin retención.

## Tareas

- [x] **3.1 Endpoint nuevo `/api/pdf`.**
  - Recibe los `.docx` que generó el navegador, con nombres neutros (`documento-001.docx`).
  - Responde el ZIP de PDF en la misma respuesta.
  - El navegador vuelve a ponerles los nombres reales.
- [x] **3.2 API de ConvertAPI sin el SDK.**
  - El archivo va en la misma petición de conversión, con `StoreFile=false`.
  - Verificar con su documentación que la respuesta trae el PDF dentro y que no se usa su almacenamiento.
- [x] **3.3 Sin rastros en el servidor.** Procesar en memoria o en una carpeta temporal que se borra en `finally`, haya o no errores.
- [x] **3.4 Confirmación antes de cada envío.** Un diálogo explica que los documentos se envían a ConvertAPI, un servicio fuera de Colombia, y enlaza su [política de privacidad](https://www.convertapi.com/static/docs/compliance/CONVERTAPI_PRIVACY_POLICY_AND_DATA_PROCESSING_TERMS.pdf). Sin confirmación no se envía nada.
- [x] **3.5 Quitar el SDK `convertapi`** de las dependencias.
- [x] **3.6 Pruebas sin llamar a ConvertAPI de verdad.** Un servidor falso local, configurado con una variable de entorno, recibe las peticiones.
- [x] **3.7 Clave de ConvertAPI:** confirmar que solo existe en las variables de entorno de Render y nunca llega al navegador.

## Archivos

- [src/integrations/convertapi.js](../../src/integrations/convertapi.js): la llamada a ConvertAPI (`StoreFile=false`).
- [src/services/pdf.service.js](../../src/services/pdf.service.js) y [src/controllers/pdf.controller.js](../../src/controllers/pdf.controller.js)
- [public/features/download/pdf.js](../../public/features/download/pdf.js) y [public/features/download/download.js](../../public/features/download/download.js) (confirmación antes de enviar)
- `package.json`

## Pruebas y criterios de terminado

- [x] Después de convertir no queda ningún archivo en el servidor, tampoco si ConvertAPI falla.
- [x] Las peticiones que llegan al servidor falso no contienen nombres reales, y llevan `StoreFile=false`.
- [x] Sin confirmación no sale ninguna petición. Se comprueba en la pestaña «Red».
- [x] Los PDF descargados conservan los nombres asignados.

## Alternativas, si no se confirma la opción a

- **LibreOffice en el propio servidor:** sin terceros aparte de Render, pero con más memoria y despliegue con Docker.
- **«Guardar como PDF» desde el navegador:** de a un documento y con diseño aproximado.

## Resultado

**Cómo quedó:**
- [src/integrations/convertapi.js](../../src/integrations/convertapi.js) llama a `POST https://v2.convertapi.com/convert/docx/to/pdf` sin el SDK:
  - el archivo va en el campo `File` de la misma petición, siempre como `documento.docx`;
  - `StoreFile=false` y `Accept: application/octet-stream`: el PDF vuelve en la respuesta, sin almacenamiento de ConvertAPI;
  - la clave va en la cabecera `Authorization: Bearer`, no en la URL;
  - si ConvertAPI responde un error, el registro guarda solo su código (por ejemplo `CONVERTAPI_5001`);
  - si la clave no sirve (401) o la cuenta no tiene conversiones o está inactiva (402 o 403, por ejemplo `CONVERTAPI_4030`), `/api/pdf` responde 503 con «La conversión a PDF no está disponible en este momento», porque reintentar no lo arregla. Los demás errores responden 502 y piden reintentar.
- Todo ocurre en memoria: el servidor ya no usa carpetas temporales (3.3).
- Se quitó el SDK `convertapi` (3.5). La dirección se puede cambiar con `CONVERT_API_URL`, que usan las pruebas.
- El diálogo `pdfModal` reemplaza al `confirm()` de la fase 2. Se abre en cada clic en «Todos en PDF» y enlaza la política de ConvertAPI.

**Cambios respecto al plan (3.1):** `/api/pdf` convierte un documento por petición y responde el PDF, no un ZIP. El navegador envía 4 a la vez, les vuelve a poner los nombres reales y arma el ZIP. Así ninguna petición lleva el lote completo.

**Pruebas:**
- [test/backend/pdf.test.js](../../test/backend/pdf.test.js), con un ConvertAPI falso local: método, ruta, `StoreFile=false`, `Accept`, la clave solo en `Authorization`, el nombre neutro aunque el navegador envíe el real, el error 502 en JSON si ConvertAPI falla, el 503 si la cuenta no tiene conversiones o la clave no sirve, sin archivos temporales, la clave nunca en la página, en las respuestas ni en el código del navegador, y registros sin datos.
- En Edge, con el ConvertAPI falso: con el diálogo abierto y después de «Cancelar» no sale ninguna petición; al confirmar salen las 8; los PDF del ZIP tienen los mismos nombres que los Word; el foco vuelve al botón al cancelar.

**Pendiente con el abogado:** ConvertAPI dice en su página que con `StoreFile=false` la conversión ocurre en memoria y nada se escribe en disco, pero no lo publica como política formal ni dice cuánto conserva el archivo recibido. Queda anotado en los [pendientes legales](pendientes.md), punto 6.
