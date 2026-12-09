# Fase 5. Autorización y aviso de privacidad

[← Volver al plan](README.md)

**Estado:** hecha, en revisión (5 dic. 2026). Faltan los datos del responsable · **Esfuerzo:** medio día · **Depende de:** fases 2 y 3

## Objetivo

Antes de cargar cualquier archivo, el usuario recibe un aviso claro y da su autorización con casillas sin marcar, una por cada finalidad. Los textos reflejan el papel acordado para DocuMapper: no recibe el contenido de los archivos, salvo en el PDF, y quien carga el listado responde ante sus titulares.

## Tareas

- [x] **5.1 Aviso de privacidad** junto a la carga de archivos del paso 1:
  - quién opera DocuMapper (dato del responsable);
  - que los archivos se procesan en el equipo del usuario;
  - que solo salen si se pide PDF;
  - el enlace a la política.
- [x] **5.2 Casilla obligatoria, sin marcar:** «Acepto la política de tratamiento de datos y declaro que mi organización tiene autorización de los titulares para tratar los datos personales de los archivos que cargue».
- [x] **5.3 Carga desactivada hasta aceptar:** la zona de carga, el selector de archivos y el arrastre no funcionan hasta marcar la casilla 5.2.
- [x] **5.4 Confirmación antes de cada PDF:** el diálogo de la fase 3.
- [ ] **5.5 Casilla opcional, sin marcar:** «Guardar mi avance solo en este navegador, hasta por 8 horas». La usa la fase 7.
- [x] **5.6 Versión de la política.**
  - La aceptación se guarda en el navegador con la versión y la fecha.
  - Si la versión cambia, se vuelve a pedir.
  - `/api/pdf` exige la cabecera con la versión aceptada.
- [ ] **5.7 Datos sensibles y de menores:** en espera, ver los [pendientes legales](pendientes.md). Por ahora, el aviso recomienda no cargarlos sin la autorización correspondiente.
- [ ] **5.8 Prueba de la autorización:** en espera, ver los [pendientes legales](pendientes.md).

## Archivos

- [public/index.html](../../public/index.html) y una feature nueva `public/features/consent/` (JS y CSS). La aceptación vive en [public/core/state.js](../../public/core/state.js); la revisan las features data y template y [public/core/file-drop.js](../../public/core/file-drop.js) antes de cargar. shared/ no la conoce.
- Nuevo: `src/middlewares/require-consent.js`, en [src/routes/pdf.routes.js](../../src/routes/pdf.routes.js): exigir la aceptación en `/api/pdf`.

## Pruebas y criterios de terminado

- [x] Sin la casilla 5.2 no se puede cargar ningún archivo, ni con el botón, ni con el selector, ni arrastrando.
- [x] `/api/pdf` responde 403 sin la cabecera de aceptación.
- [x] Al cambiar la versión de la política, se vuelve a pedir la aceptación.
- [x] Las casillas empiezan sin marcar.
- [x] Se ven bien en claro, oscuro y celular, y funcionan con teclado.

## Resultado

**Cómo quedó:**
- **El aviso es un resumen corto** en Google Sans. La fuente se sirve desde el propio dominio: paquete `@fontsource-variable/google-sans`, licencia OFL, copiada por `pnpm run vendor`.
  - El 5 dic. 2026 el dueño pidió reducirlo: el texto de nueve secciones obligaba a desplazarse para llegar a las casillas. Ahora mide lo que su contenido, hasta el 90 % del alto; en 1366 × 768 las casillas y «Aceptar» se ven sin desplazarse. En celular ocupa toda la pantalla y solo se desplaza el texto.
  - Cinco puntos: los archivos no salen del equipo, salvo el PDF (ConvertAPI), la organización responde por los datos (con datos sensibles y de menores), la finalidad y los datos técnicos, y los derechos. Al final, una línea con el responsable, el marco legal, el enlace a la política y la versión. Cubre lo que pide el artículo 15 del Decreto 1377 de 2013; el detalle está en la [política](../../public/privacidad.html).
  - Los datos del responsable aparecen como «Dato pendiente», resaltados. No se inventaron.
  - Debajo, la casilla obligatoria 5.2 y el botón «Aceptar y continuar», desactivado hasta marcarla.
- **Cuándo se abre:**
  - la primera vez que se intenta cargar un archivo, con el botón, el selector o arrastrándolo, en el paso 1 o en el 2;
  - con el enlace «Leer el aviso de privacidad» del paso 1.

  Al aceptar, la carga sigue sola: se abre el selector de archivos o se lee el archivo arrastrado.
- **Si ya se aceptó**, el aviso muestra la fecha de aceptación y el botón «Retirar mi aceptación», que la borra (derecho a revocar).
- **[public/shared/consent.js](../../public/shared/consent.js)** guarda la aceptación en el navegador con la versión y la fecha. `withConsent` envuelve cada carga, y el `<input>` de archivos ignora cualquier archivo si no hay aceptación. Si el navegador no deja guardar, la aceptación dura mientras la página siga abierta.
- **Versión del aviso:** `2026-12-08`, en `consent.js` y en `src/config/config.js`. Una prueba exige que coincidan. [src/middlewares/consent.js](../../src/middlewares/consent.js) responde 403 en `/api/pdf` sin la cabecera `X-Politica-Version` vigente, antes de recibir el archivo.
- **5.4:** el diálogo del PDF de la fase 3.
- **5.5 (casilla opcional del avance):** visible desde la fase 7, cuando el avance guardado ya existe. Se guarda como `guardarAvance`.
- **5.7 y 5.8:** siguen en espera, ver los [pendientes legales](pendientes.md). El aviso ya recomienda no cargar datos sensibles ni de menores sin la autorización especial.
- **Enlace a la política:** desde la fase 6, la casilla y el final del aviso enlazan la política de tratamiento de datos.

**Pruebas:**
- [test/frontend/consent.test.js](../../test/frontend/consent.test.js): sin aceptación no se carga; al aceptar se guardan la versión y la fecha; si cambia la versión, se vuelve a pedir; retirar la borra; funciona con el almacenamiento bloqueado; la versión coincide con la del servidor.
- [test/backend/pdf.test.js](../../test/backend/pdf.test.js): 403 sin la cabecera o con una versión anterior, y ConvertAPI no recibe nada.
- En Edge:
  - sin aceptar, el botón, el arrastre y el selector no cargan nada;
  - las casillas empiezan sin marcar y el botón está desactivado;
  - con teclado: Enter en la zona de carga, Espacio en la casilla y Enter en «Aceptar y continuar» abren el selector, y el Excel se carga;
  - el aviso ya aceptado muestra la fecha y permite retirarla;
  - con una versión anterior guardada, se vuelve a pedir;
  - se revisaron capturas en claro, oscuro, escritorio y celular, sin errores en la consola.
