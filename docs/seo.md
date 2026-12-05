# SEO: que DocuMapper aparezca en Google

**Sitio:** https://documapper.onrender.com/
**Última actualización:** 5 de diciembre de 2026

## Lo que ya está en el código

| Archivo | Qué hace |
|---|---|
| `public/index.html` | Título y descripción para los resultados de Google, URL canónica, vista previa al compartir el enlace (Open Graph) y datos estructurados `WebApplication` de schema.org |
| `public/privacidad.html` | URL canónica y vista previa al compartir |
| `public/robots.txt` | Permite rastrear las páginas, bloquea `/api/` y señala el sitemap |
| `public/sitemap.xml` | Lista las dos páginas públicas: la app y la política de privacidad |
| `test/backend/seo.test.js` | Comprueba que todo lo anterior se sirve bien y usa el dominio publicado |

**Corrección importante:** antes, la vista previa al compartir y los datos estructurados apuntaban a `doc-generator.onrender.com`, otro dominio. Google podía tratarlos como de otro sitio.

## Lo que tienes que hacer tú (una sola vez)

Google no indexa un sitio nuevo de inmediato. Para pedírselo:

1. Entra a [Google Search Console](https://search.google.com/search-console) con tu cuenta de Google.
2. **Agregar propiedad → Prefijo de URL** y escribe `https://documapper.onrender.com/`.
   La opción **Dominio** no sirve: pide un registro DNS y `onrender.com` no es tuyo.
3. **Verifica que el sitio es tuyo** con una de estas dos opciones. Pásame lo que te dé Google y lo agrego:
   - **Archivo HTML:** Google te da un archivo como `google1234abcd.html`. Va en `public/`.
   - **Etiqueta HTML:** Google te da una línea `<meta name="google-site-verification" content="...">`. Va en el `<head>` de `public/index.html`.
4. Publica el cambio en Render y pulsa **Verificar**.
5. En **Sitemaps**, envía `sitemap.xml`.
6. En **Inspección de URLs**, pega `https://documapper.onrender.com/` y pulsa **Solicitar indexación**.

Después, Google suele tardar entre unos días y unas semanas en mostrar la página. En **Rendimiento** verás con qué búsquedas aparece.

## Comprobar que funciona

- [Prueba de resultados enriquecidos](https://search.google.com/test/rich-results): pega la URL y debe reconocer la aplicación web.
- En Google, busca `site:documapper.onrender.com`. Si aparece, ya está indexado.
- Comparte el enlace en WhatsApp o LinkedIn: debe salir el título, la descripción y el logo.

## Límites que conviene conocer

- **El subdominio `onrender.com`.** Funciona, pero un dominio propio, como `documapper.co`, posiciona y genera más confianza. Si lo compras, hay que cambiar el dominio en `index.html`, `privacidad.html`, `robots.txt` y `sitemap.xml`, y la prueba `seo.test.js` avisará si falta alguno.
- **El plan gratuito de Render** apaga el servidor tras un rato sin visitas, y la primera carga tarda cerca de un minuto. Google mide la velocidad: si el sitio crece, conviene un plan que no se apague.
- **La app se dibuja con JavaScript.** Google lo ejecuta, pero lee mejor el texto que viene en el HTML. Si quieres posicionar búsquedas como «generar certificados desde Excel», lo que más ayuda es una página de presentación con texto propio y ejemplos de uso.
- **La imagen al compartir** es el logo. Una imagen de 1200 × 630 con el nombre y una captura de la app se vería mejor en redes. Si la creas, cambia `og:image` y sus medidas en `index.html` y usa `summary_large_image` en `twitter:card`.

## Al cambiar algo

- Si agregas una página pública, súmala a `sitemap.xml` y a la lista de la prueba `seo.test.js`.
- Si cambias el contenido de una página, actualiza su `lastmod` en `sitemap.xml`.
- El título debe tener hasta 60 caracteres y la descripción entre 70 y 160. La prueba lo comprueba.
