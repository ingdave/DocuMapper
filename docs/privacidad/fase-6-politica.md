# Fase 6. Página «Política de tratamiento de datos»

[← Volver al plan](README.md)

**Estado:** hecha, en revisión (5 dic. 2026). Faltan los datos del responsable y la revisión legal · **Esfuerzo:** medio día · **Depende de:** fases 3, 4 y 5, y los datos del responsable

## Objetivo

Publicar `public/privacidad.html`, una página pública con la política. Debe ser fácil de encontrar, verdadera respecto al código publicado y sin promesas absolutas.

## Tareas

- [x] **6.1 Página** con el mismo diseño, modo oscuro y versión celular de la app.
- [x] **6.2 Enlaces:**
  - pie de la barra lateral;
  - créditos en celular;
  - aviso del paso 1;
  - diálogo del PDF.
- [x] **6.3 Contenido:**
  - [x] Aviso de privacidad.
  - [x] Responsable: nombre, identificación, domicilio, correo y teléfono. *Los entrega el dueño.*
  - [x] Marco legal: artículo 15 de la Constitución, Ley 1581 de 2012 y Decreto 1377 de 2013, compilado en el Decreto 1074 de 2015.
  - [x] Papel de DocuMapper: procesa los archivos en el equipo del usuario y no recibe su contenido, salvo en el PDF. La organización que carga el listado es la responsable ante sus titulares y declara tener su autorización.
  - [x] Datos que se tratan: contenido de los archivos (en el equipo), datos técnicos (IP y navegador) y preferencias en el navegador. No hay cookies, analítica ni publicidad.
  - [x] Finalidad única: generar los documentos que pide el usuario.
  - [x] Dónde y por cuánto tiempo: tabla con los tiempos reales del código publicado.
  - [x] **¿Se entregan a terceros?**
    - No: no se venden, no se ceden y no se comparten.
    - Por qué: el procesamiento ocurre en el equipo del usuario y la app no tiene cuentas, base de datos ni analítica.
    - Excepciones:
      - Render, que entrega la página;
      - ConvertAPI, solo al pedir PDF y con confirmación;
      - autoridades, por orden legal.

      Cada una con enlace a su [política de privacidad](https://render.com/privacy) y su DPA (Render: [privacidad](https://render.com/privacy), [DPA](https://render.com/dpa); ConvertAPI: [política y términos](https://www.convertapi.com/static/docs/compliance/CONVERTAPI_PRIVACY_POLICY_AND_DATA_PROCESSING_TERMS.pdf)).
  - [x] Medidas de seguridad, en lenguaje claro: las de las fases 1 a 4.
  - [x] Derechos del titular: conocer, actualizar, rectificar, suprimir, revocar, pedir prueba de la autorización, ser informado y quejarse ante la SIC.
  - [x] Cómo ejercerlos y plazos:
    - consultas: 10 días hábiles, prorrogables 5 más avisando;
    - reclamos: 15 días hábiles, prorrogables 8 más explicando el motivo.

    Canal: el correo del responsable.
  - [x] Botón «Borrar los datos»: elimina la aceptación y el avance guardado.
  - [x] Vigencia, versión y cómo se avisan los cambios.
- [x] **6.4 Redacción sin «garantizamos»:** se describen las medidas y las excepciones.
- [x] **6.5 Lo que queda en espera** ([pendientes](pendientes.md)) se marca en la página como «en construcción» o se deja fuera hasta resolverlo con el abogado.

## Archivos

- Nuevos: `public/privacidad.html` y su script para el botón de borrado.
- Cambian: [public/index.html](../../public/index.html) (enlaces). Los estilos de página de texto van en un archivo nuevo de `public/shared/styles/`, para reutilizar los tokens y la base.

## Pruebas y criterios de terminado

- [x] Cada dato técnico de la página coincide con el código: tiempos, proveedores, qué se guarda y dónde.
- [x] La página se encuentra en máximo un clic desde cualquier paso.
- [x] El botón de borrado deja vacíos el almacenamiento local y IndexedDB.
- [x] Se ve bien en claro, oscuro y celular, y pasa la revisión de CSP de la fase 4.

## Resultado

**Cómo quedó:**
- [public/privacidad.html](../../public/privacidad.html) usa los mismos colores, modo oscuro y botón de tema de la app, y el texto va en Google Sans como el aviso. Estilos en [policy.css](../../public/features/privacy/policy.css); script en [policy-page.js](../../public/features/privacy/policy-page.js), sin scripts en línea para cumplir la CSP.
- **Secciones:** las 15 de la tarea 6.3, con un índice. Un aviso al inicio dice que está en revisión legal.
- **Datos que esperan al dueño:** responsable (nombre, identificación, domicilio, correo, teléfono) y fecha de vigencia. Aparecen como «Dato pendiente».
- **Partes «En construcción»**, que esperan al abogado ([pendientes](pendientes.md)): acuerdo de transmisión al exterior (6), datos sensibles y de menores (5), prueba de la autorización (1) y procedimiento interno de consultas y reclamos (2).
- **La tabla «Dónde y por cuánto tiempo» describe el código publicado:**
  - archivos en la memoria del navegador hasta cerrar, recargar o «Empezar de nuevo»;
  - el documento del PDF, en la memoria del servidor solo durante la conversión;
  - ConvertAPI, con `StoreFile=false`;
  - la aceptación y las preferencias, en el almacenamiento local;
  - los registros sin datos personales en Render, de 7 a 30 días según el plan;
  - la IP en Render, según su política.

  No menciona el avance guardado porque todavía no existe; se agrega en la fase 7.
- **Botón «Borrar los datos»:** vacía el almacenamiento local y de sesión y borra las bases de IndexedDB del sitio.
- **Enlaces (6.2):** todos abren la política en una ventana dentro de la app, al 95 % de la pantalla, para no perder el trabajo cargado (antes se abrían en otra pestaña).
  - barra lateral, como «Política de privacidad», visible en todos los pasos;
  - créditos en celular;
  - aviso de privacidad, en la casilla de aceptación y al final del texto;
  - diálogo del PDF;
  - guía de uso.
- **Sin promesas absolutas (6.4):** se describen las medidas y se aclara que ningún sistema conectado a internet está libre de riesgos.

**Pruebas:**
- [test/backend/policy.test.js](../../test/backend/policy.test.js):
  - la página lleva las cabeceras de seguridad, sus archivos existen y no tiene scripts en línea;
  - hay enlace en la barra lateral, en los créditos de celular, en el aviso y en el diálogo del PDF, todos dentro de la app;
  - el tamaño máximo coincide con `config.maxArchivoMb` y aparecen los enlaces de Render y ConvertAPI;
  - el código no usa cookies ni analítica;
  - no hay promesas absolutas, los plazos son los de la ley y lo pendiente está marcado.
- **En Edge:**
  - el enlace de la barra lateral abre otra pestaña y la app sigue en su lugar;
  - la página se desplaza y usa Google Sans;
  - el botón de borrado deja vacíos el almacenamiento local e IndexedDB;
  - sin bloqueos de CSP ni errores en la consola;
  - capturas en claro, oscuro y celular.

**Pendiente:** el plan de Render que usa el sitio. Con él, el plazo de los registros (7, 14 o 30 días) se puede decir exacto.
