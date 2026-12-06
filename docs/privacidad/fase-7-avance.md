# Fase 7. Avance guardado en el navegador

[← Volver al plan](README.md)

**Estado:** hecha, en revisión (5 dic. 2026) · **Esfuerzo:** medio día · **Depende de:** fase 5 · **Duración:** 8 horas, aprobada el 4 dic. 2026

## Objetivo

Que recargar la página no obligue a cargar todo de nuevo, sin que los datos salgan del navegador y solo si el usuario lo autorizó con la casilla opcional de la fase 5.

## Tareas

- [x] **7.1 Guardado en IndexedDB.**
  - Qué se guarda:
    - filas y columnas de la hoja de cálculo;
    - el archivo de la plantilla;
    - las conexiones y los formatos;
    - el prefijo, el mes y la columna de nombres;
    - el paso actual.
  - Va con una versión de estructura y la hora de vencimiento.
- [x] **7.2 Un solo punto de guardado.** Al final de `render()`, agrupando los cambios seguidos, por ejemplo uno cada 400 ms.
- [x] **7.3 Restaurar al abrir la página.**
  - Si hay avance vigente, se vuelven a dibujar la tabla, las etiquetas, las conexiones, los nombres y la vista previa.
  - Se abre el último paso al que se puede llegar.
  - Aparece el aviso «Recuperamos tu avance de las 3:40 p. m.».
- [x] **7.4 Borrado:**
  - al vencer el plazo;
  - con «Empezar de nuevo»;
  - al desmarcar la casilla;
  - con el botón de la página de política (fase 6).
- [x] **7.5 Casos especiales:**
  - en modo privado, o con el almacenamiento bloqueado, la app funciona como hoy, sin recordar;
  - si la versión de estructura cambia, se descarta lo guardado;
  - con dos pestañas abiertas, gana la última que guardó.
- [x] **7.6** Separar el arranque de la app de «Empezar de nuevo»: hoy los dos usan `resetApp()` ([core/workflow.js](../../public/core/workflow.js), llamado desde [main.js](../../public/main.js)).

## Archivos

- Una feature nueva `public/features/progress/`, y [public/core/state.js](../../public/core/state.js) para guardar y restaurar el estado.

## Pruebas y criterios de terminado

- [x] Al recargar en cada uno de los 5 pasos se recupera el trabajo, incluida la vista previa de la plantilla.
- [x] Sin la casilla no se guarda nada; IndexedDB queda vacío.
- [x] Vencido el plazo no se recupera nada y lo guardado se borra.
- [x] «Empezar de nuevo» deja IndexedDB vacío.
- [x] Con el almacenamiento bloqueado, la app funciona sin errores.

## Resultado

**Cómo quedó:**
- [public/shared/progress-store.js](../../public/shared/progress-store.js): qué se guarda (`buildSnapshot`), si sirve (`isUsable`), a qué paso se vuelve (`reachableStep`) y la lectura, escritura y borrado en IndexedDB (base `documapper-avance`).
  - Se guardan la hoja de cálculo, la plantilla (sus bytes y etiquetas), las conexiones, los formatos, las sugerencias, el prefijo, el mes, la columna de nombres y el paso.
  - Cada operación abre y cierra la base, así que borrarla nunca queda bloqueado.
- [public/core/progress.js](../../public/core/progress.js):
  - `scheduleSave()` va al final de `render()` y agrupa los cambios en uno cada 400 ms. También guarda al cerrar o recargar la página (`pagehide`).
  - `restoreProgress()` vuelve a dibujar todo y muestra «Recuperamos tu avance de las 12:51 a. m.».
  - `forgetProgress()` borra la base.
- **7.6:** `startApp()` (abrir la página) y `resetApp()` («Empezar de nuevo», que además borra el avance) quedaron separados en [workflow.js](../../public/core/workflow.js).
- **La casilla opcional del aviso (5.5) ya se muestra.** Antes de aceptar empieza sin marcar. Con el aviso aceptado muestra lo elegido y se aplica al instante: al marcarla se guarda, al desmarcarla se borra. `setGuardarAvance` cambia la casilla sin cambiar la fecha de aceptación.
- **Se borra:**
  - al vencer, cuando se abre la página después de las 8 horas;
  - con «Empezar de nuevo»;
  - al desmarcar la casilla;
  - al retirar la aceptación;
  - con el botón de la política.

**Decisiones:**
- **Las 8 horas cuentan desde el último cambio,** no desde el primero. Lo vencido se borra la próxima vez que se abre DocuMapper: el navegador no deja borrar nada con la página cerrada.
- **Los documentos generados no se guardan:** pesan mucho (hasta 500 MB) y se vuelven a generar en segundos. Por eso, al recargar en el paso 5, se vuelve al paso 4.
- **El paso recuperado** es el último al que se puede llegar con lo guardado. Por ejemplo, con un campo sin conectar se abre el paso 3.
- **La política y el aviso describen el avance guardado** (secciones 5, 7 y 14 de la política, y la casilla opcional del aviso con su explicación). La versión sigue siendo `2026-12-05` porque el texto aún no se ha publicado. Si se publica antes de algún cambio, hay que subir la versión.

**Pruebas:**
- [test/frontend/progress.test.js](../../test/frontend/progress.test.js): lo guardado y lo que no, el vencimiento a las 8 horas, que se pueda clonar para IndexedDB, versión y vencimiento, el paso al que se vuelve, `render()` como único punto de guardado y que «Empezar de nuevo» borre.
- [test/frontend/consent.test.js](../../test/frontend/consent.test.js): cambiar la casilla del avance conserva la fecha de aceptación.
- **En Edge:**
  - sin la casilla, IndexedDB queda vacío y al recargar no se recupera nada;
  - con la casilla, al recargar en cada paso se recupera el trabajo: la tabla (paso 1), la plantilla con su vista previa (paso 2), las 6 conexiones (paso 3), y el prefijo y el mes (paso 4). En el paso 5 se vuelve al paso 4;
  - lo vencido no se recupera y la base se borra;
  - «Empezar de nuevo» y desmarcar la casilla dejan IndexedDB vacío;
  - con IndexedDB y el almacenamiento local bloqueados, la app carga el Excel sin errores;
  - sin errores en la consola.
- **No probado en el navegador:** dos pestañas a la vez. Gana la última que guardó, porque ambas escriben la misma clave.
