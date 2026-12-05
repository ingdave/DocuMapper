# Fase 4. Cabeceras de seguridad y menos terceros

[← Volver al plan](README.md)

**Estado:** hecha, en revisión (5 dic. 2026) · **Esfuerzo:** medio día · **Depende de:** fase 2

## Objetivo

- Que la página solo pueda comunicarse con su propio dominio. La única excepción es el PDF, que pasa por nuestro servidor.
- Que ningún proveedor externo reciba la IP de los usuarios solo por abrir la página.

## Tareas

- [x] **4.1 Todo desde el propio dominio.**
  - Bootstrap (CSS y JS), Bootstrap Icons con su fuente, docx-preview, JSZip y las fuentes Bricolage Grotesque, Hanken Grotesk y Spline Sans Mono, en `public/vendor/`.
  - Todas tienen licencias que lo permiten (MIT y OFL).
  - Así jsDelivr y Google Fonts dejan de recibir la IP de los usuarios.
- [x] **4.2 Política de seguridad de contenido (CSP):**
  - `default-src 'self'` y `connect-src 'self'`;
  - `img-src 'self' data: blob:` y `font-src 'self' data:`, que la vista previa necesita para las imágenes y fuentes de la plantilla;
  - `style-src 'self' 'unsafe-inline'`: docx-preview inserta estilos;
  - `object-src 'none'`, `base-uri 'self'`, `form-action 'self'` y `frame-ancestors 'none'`.
- [x] **4.3 Otras cabeceras:**
  - `Referrer-Policy: no-referrer`, `X-Content-Type-Options: nosniff`, `Strict-Transport-Security` y `Permissions-Policy`;
  - `Cache-Control: no-store` en la API;
  - quitar `X-Powered-By`.
- [x] **4.4 Revisar la consola** en los 5 pasos, en modo claro y oscuro, buscando bloqueos de CSP. Incluye la vista previa de la plantilla y el botón de tema.
- [x] **4.5 Enlaces externos.** GitHub, LinkedIn y el portafolio se abren con `rel="noopener noreferrer"`.

## Archivos

- Nuevo: `src/middlewares/security-headers.js`, montado en [src/app.js](../../src/app.js): cabeceras.
- [public/index.html](../../public/index.html) y [public/features/template/preview.js](../../public/features/template/preview.js), que cargan las librerías de vista previa.
- Nuevo: `public/vendor/`.

## Pruebas y criterios de terminado

- [x] Una prueba automática verifica que las cabeceras están en la página y en la API.
- [x] La pestaña «Red» solo muestra peticiones al propio dominio durante todo el flujo, salvo `/api/pdf`.
- [x] La consola no muestra errores de CSP.
- [x] La página no se puede mostrar dentro de un `iframe` de otro sitio.

## Resultado

**Cómo quedó:**
- `pnpm run vendor` ([scripts/vendor.mjs](../../scripts/vendor.mjs)) copia a `public/vendor/` Bootstrap 5.3.0, Bootstrap Icons 1.13.1, JSZip 3.10.1, docx-preview 0.4.1 y las fuentes, con las mismas versiones que se usaban desde el CDN. Las fuentes salen de los paquetes de Fontsource (licencia OFL); Bricolage Grotesque conserva su eje de tamaño óptico. También copia las licencias a `public/vendor/licencias/`. Esos paquetes quedaron como `devDependencies`, porque solo los usa el script.
- [src/middlewares/security-headers.js](../../src/middlewares/security-headers.js) pone las cabeceras en todas las respuestas:
  - **CSP:** `default-src 'self'`, `connect-src 'self'`, `object-src 'none'`, `base-uri 'self'`, `form-action 'self'` y `frame-ancestors 'none'`. Para la vista previa, `style-src 'self' 'unsafe-inline'`, `img-src 'self' data: blob:` y `font-src 'self' data: blob:`. `blob:` en fuentes no estaba en el plan: docx-preview muestra así las fuentes incrustadas en la plantilla.
  - **Scripts:** `script-src 'self'` más el hash del mapa de importación, calculado al arrancar a partir de `index.html`. Sin `'unsafe-inline'` ni `'unsafe-eval'`. Se revisaron las librerías: ninguna usa `eval`, y el único `new Function` (en JSZip) está en una rama que el código nunca usa.
  - **Otras:** `Referrer-Policy: no-referrer`, `X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Strict-Transport-Security`, `Permissions-Policy`, `Cross-Origin-Opener-Policy` y `Cross-Origin-Resource-Policy`, y `Cache-Control: no-store` en `/api`. Se quitó `X-Powered-By`.
- Los enlaces a GitHub, LinkedIn y el portafolio llevan `rel="noopener noreferrer"`.

**Pruebas:**
- [test/backend/headers.test.js](../../test/backend/headers.test.js): cabeceras en la página, los archivos y la API; la CSP sin otros dominios; el hash del mapa de importación; ningún `<script>` ni `<link>` a otro dominio; ninguna referencia a CDN o Google Fonts en el código propio; enlaces externos con `noreferrer`.
- En Edge, los 5 pasos en modo claro y oscuro, con la vista previa, el diálogo del PDF y el botón de tema: ningún bloqueo de CSP, ninguna petición a otro dominio, ningún error en la consola, y las fuentes y los íconos cargan. Una página de otro origen que incrusta DocuMapper en un `iframe` recibe el bloqueo del navegador.

**Pendiente:** al publicar en Render, revisar con las herramientas del navegador que `Strict-Transport-Security` llega por HTTPS. En `localhost` el navegador la ignora.
