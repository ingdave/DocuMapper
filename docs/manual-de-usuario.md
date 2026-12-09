# Manual de usuario de DocuMapper

DocuMapper une una hoja de cálculo con una plantilla de Word y crea un documento por cada fila. Sirve para cartas, certificados, informes, cuentas de cobro o contratos que solo cambian en algunos datos.

Es una aplicación web: no se instala ni pide una cuenta. Para usarla, entra a **[documapper.onrender.com](https://documapper.onrender.com/)**.

Este manual también está dentro de la aplicación: haz clic en **Guía de uso**, en la columna de la izquierda, y se abre en la sección del paso en que estás.

![Recorrido por la pantalla de DocuMapper: el panel de pasos, la Guía de uso, el modo oscuro y la política de privacidad](../public/assets/guia/interfaz-general.gif)

---

## Cómo usar este manual

El manual está dividido en páginas cortas, una por cada paso de la aplicación. Cada página tiene:

- **Animaciones** que muestran el paso completo, con el cursor y un subtítulo numerado para cada acción.
- **Cómo hacerlo**, en una lista numerada.
- **Botones y opciones**: una tabla con cada botón del paso y para qué sirve.
- **Mensajes que puedes ver**: qué significa cada aviso y qué hacer.

Si encuentras una palabra que no conoces, búscala en el [glosario](manual/glosario.md).

## Contenido

| Página | Qué encuentras |
|---|---|
| [Conoce la pantalla](manual/00-conoce-la-pantalla.md) | Las partes de la aplicación, los botones que están en todos los pasos y el aviso de privacidad |
| [Paso 1. Carga tus datos](manual/01-carga-tus-datos.md) | Cómo preparar y cargar la hoja de cálculo |
| [Paso 2. Carga tu plantilla](manual/02-carga-tu-plantilla.md) | Cómo escribir las etiquetas en Word y cargar la plantilla |
| [Paso 3. Conecta los campos](manual/03-conecta-los-campos.md) | Cómo indicar qué columna llena cada etiqueta y con qué formato |
| [Paso 4. Nombra y genera](manual/04-nombra-y-genera.md) | Cómo se llamarán los archivos y cómo generarlos |
| [Paso 5. Descarga tus documentos](manual/05-descarga-tus-documentos.md) | Cómo revisar y descargar en Word o en PDF |
| [Glosario](manual/glosario.md) | Las palabras que usa la aplicación, explicadas |
| [Problemas y preguntas frecuentes](manual/problemas-y-preguntas.md) | Los mensajes de error, sus causas y las dudas más comunes |

---

## DocuMapper en cinco pasos

| Paso | En el panel se llama | Qué haces |
|---|---|---|
| 1 | **Datos** | Cargas la hoja de cálculo. Cada fila será un documento. |
| 2 | **Plantilla** | Cargas el Word con las etiquetas entre llaves, como `{Nombre}`. |
| 3 | **Conexión** | Indicas qué columna del Excel llena cada etiqueta. |
| 4 | **Nombres** | Decides cómo se llamarán los archivos y los generas. |
| 5 | **Descarga** | Guardas los documentos en Word o en PDF, uno a uno o todos en un ZIP. |

La aplicación solo pasa de un paso a otro cuando tú lo decides, salvo al terminar de generar: entonces abre el paso 5.

## Qué necesitas

### Un navegador actualizado

Chrome, Edge, Firefox o Safari, en su versión más reciente. Funciona en computador y en celular.

### Conexión a internet

La necesitas para abrir la página y para convertir a PDF. Los documentos de Word se generan en tu propio navegador.

### Tus dos archivos

- **Hoja de cálculo** con los datos: Excel (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`), LibreOffice (`.ods`), Numbers (`.numbers`), `.csv` o `.tsv`. Más detalles en el [paso 1](manual/01-carga-tus-datos.md).
- **Plantilla de Word** (`.docx`) con las etiquetas entre llaves. Más detalles en el [paso 2](manual/02-carga-tu-plantilla.md).

Cada archivo puede pesar hasta **25 MB**.

### ¿Y el equipo?

No hay requisitos mínimos fijos. Como los documentos se generan en tu navegador, los lotes grandes usan más memoria. Si la generación falla o se pone lenta, cierra otras pestañas o divide el Excel en partes.

## Practica con los archivos de ejemplo

¿Es tu primera vez? Usa los archivos de ejemplo. Tienen datos ficticios, así que puedes probar sin usar los tuyos. Los encuentras en el paso 1 (**Descargar Excel de ejemplo**), en el paso 2 (**Descargar plantilla de ejemplo**) y en la **Guía de uso**, en la sección *Archivos para practicar*.

Las animaciones de este manual se grabaron con esos mismos archivos: 8 filas y 6 etiquetas.

## Tus archivos y tu privacidad

- DocuMapper lee tus archivos, genera los documentos y arma el ZIP **en tu navegador**. Para crear documentos de Word, tus archivos no se envían a ningún servidor.
- La única excepción es el **PDF**: para crearlo, cada documento se envía a ConvertAPI, un servicio externo, y la aplicación te pide confirmación antes de cada envío.
- Antes de cargar tu primer archivo, la aplicación te muestra el **aviso de privacidad** y te pide aceptarlo.

Los detalles están en [Conoce la pantalla](manual/00-conoce-la-pantalla.md#el-aviso-de-privacidad) y en la [política de tratamiento de datos](https://documapper.onrender.com/privacidad.html).
