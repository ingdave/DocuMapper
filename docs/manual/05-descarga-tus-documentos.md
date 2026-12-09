[← Paso 4. Nombra y genera](04-nombra-y-genera.md) · [Índice](../manual-de-usuario.md) · [Glosario →](glosario.md)

# Paso 5. Descarga tus documentos

En el panel de pasos se llama **Descarga**. Aquí ves la lista de los documentos generados, puedes revisarlos sin descargarlos y los guardas en tu equipo, en Word o en PDF.

![Animación: se abre la vista previa de un documento, se descarga uno solo, se cambia a tarjetas y de vuelta a lista, se busca Carla y se descarga el ZIP en Word](../../public/assets/guia/paso-5-descargar.gif)

## Cómo se ve este paso

- Arriba, cuántos documentos hay, por ejemplo *8 documentos*, el buscador y los botones para verlos **en lista** o **en tarjetas**.
- Debajo, un renglón (o una tarjeta) por documento, con su nombre, su tamaño y dos íconos: **Ver en PDF** y **Descargar**.
- Abajo, en la barra guía, **Listos para descargar** y los botones **ZIP en Word** y **ZIP en PDF**.

## Cómo hacerlo

1. **Revisa uno o dos documentos.** Haz clic en el nombre de un documento: se abre en una ventana, sin descargarlo. Ciérrala con la tecla **Esc** o con un clic afuera.
2. **Descarga lo que necesites:**
   - **Todos en Word:** haz clic en **ZIP en Word**. Se descarga `documentos.zip`.
   - **Todos en PDF:** haz clic en **ZIP en PDF** y confirma el envío. Se descarga `documentos-pdf.zip`.
   - **Uno solo en Word:** haz clic en el ícono **Descargar** (la flecha azul) de ese documento.
   - **Uno solo en PDF:** haz clic en el ícono **Ver en PDF** (la hoja roja) y después en **Convertir a PDF**.
3. **Busca la descarga** en tu carpeta de *Descargas*. Si es un ZIP, ábrelo o extráelo para ver los documentos.

Los documentos existen solo mientras la página esté abierta. **Descárgalos antes de cerrarla.**

## Documentos en PDF

DocuMapper crea los documentos de Word en tu navegador. Para convertirlos a PDF, en cambio, cada documento se envía a **ConvertAPI**, un servicio externo ubicado fuera de Colombia. Viaja sin su nombre real y, según ConvertAPI, se convierte sin guardarlo. Por eso la aplicación te pide confirmación **antes de cada envío**.

![Animación: Ver en PDF muestra la cara PDF del documento; Convertir a PDF abre la confirmación y Cancelar la cierra sin enviar nada; ZIP en PDF también pide confirmación](../../public/assets/guia/paso-5-pdf.gif)

### Las dos caras de cada documento

Cada documento tiene dos caras, como una tarjeta que se voltea:

| Cara | Cómo se ve | Qué tiene |
|---|---|---|
| **Word** (la que ves al llegar) | Logo de Word y nombre `.docx` | El tamaño, el ícono **Ver en PDF** y el ícono **Descargar** |
| **PDF** | Fondo rojo claro, logo de PDF y nombre `.pdf` | *Sin convertir* o el tamaño del PDF, el botón **Convertir a PDF** o **Descargar PDF**, y el ícono **Ver en Word** |

Un documento que ya convertiste no se vuelve a enviar: su cara PDF muestra **Descargar PDF**.

### La ventana de confirmación

| Botón | Para qué sirve |
|---|---|
| **Enviar y convertir** | Envía el documento (o todos, si usaste **ZIP en PDF**) a ConvertAPI, lo convierte y lo descarga |
| **Cancelar** | Cierra la ventana. No se envía nada. |
| Enlaces a las políticas | Nuestra política de tratamiento de datos se abre en una ventana dentro de la aplicación. La de ConvertAPI (en inglés) se abre en otra pestaña. |

Si prefieres que tus documentos no salgan de tu equipo, descárgalos en Word y conviértelos tú mismo desde Word con **Archivo > Guardar como > PDF**.

## Botones y opciones de este paso

| Botón u opción | Dónde está | Para qué sirve |
|---|---|---|
| Nombre del documento | En cada renglón o tarjeta | Abre la vista previa del documento sin descargarlo |
| Ícono **Descargar** (flecha azul) | A la derecha de cada documento | Descarga solo ese documento en Word |
| Ícono **Ver en PDF** (hoja roja) | A la derecha de cada documento | Voltea el documento a su cara PDF. No envía nada todavía. |
| **Convertir a PDF** | Cara PDF | Pide confirmación, convierte ese documento y lo descarga |
| **Descargar PDF** | Cara PDF, después de convertir | Descarga otra vez el PDF, sin volver a enviarlo |
| Ícono **Ver en Word** | Cara PDF | Voltea el documento de vuelta a su cara Word |
| **Buscar por nombre** | Arriba a la derecha | Filtra la lista mientras escribes. Aparece cuando hay 8 documentos o más. |
| **Lista** y **Tarjetas** | Arriba a la derecha, junto al buscador | Cambian cómo se ven los documentos. El navegador recuerda tu elección. |
| **ZIP en Word** | Barra guía | Descarga todos los documentos de Word en un archivo `documentos.zip` |
| **ZIP en PDF** | Barra guía | Pide confirmación, convierte todos a PDF y los descarga en `documentos-pdf.zip` |
| **Atrás** | Barra guía | Vuelve al paso 4, por ejemplo para cambiar los nombres. Los documentos generados se conservan hasta que cambies algo. |
| **Empezar de nuevo** | Barra guía | Borra todo para empezar otro lote. Después de descargar un ZIP pasa a ser el botón principal, en rojo. |

## Mensajes que puedes ver

| Mensaje | Dónde aparece | Qué significa o qué hacer |
|---|---|---|
| **Listos para descargar** | Barra guía | Los documentos están listos. Elige cómo descargarlos. |
| **La descarga empezó** | Barra guía, después de un ZIP | Búscala en tu carpeta de Descargas. Puedes volver a descargarla mientras no cierres la página. |
| Preparando el ZIP con tus documentos | Barra guía | Se está armando el ZIP. Espera unos segundos. |
| Convirtiendo 3 de 8 documentos a PDF | Barra guía | Avance de la conversión. No cierres la ventana. |
| No se pudieron generar los documentos de estos registros: … | Arriba de la lista, en amarillo | Esas filas fallaron. El registro 1 es la primera fila con datos de tu Excel. Revisa esas filas y vuelve a generar. |
| 2 documentos se reemplazaron por tener el mismo nombre que otro. | Arriba de la lista, en amarillo | Había nombres repetidos. Vuelve al paso 4 y elige otra columna. |
| Ningún documento coincide con tu búsqueda. | Debajo del buscador | Revisa lo que escribiste o borra la búsqueda |
| No pudimos mostrar este documento, pero puedes descargarlo para abrirlo en Word. | Vista previa | La vista previa falló, pero el documento está bien. Descárgalo. |

Los errores de la conversión a PDF están en [Problemas y preguntas frecuentes](problemas-y-preguntas.md#paso-5-descarga).

## Consejos

- **Abre dos o tres documentos** con la vista previa antes de descargar todo el lote.
- **¿Necesitas cambiar algo?** No hace falta empezar de nuevo: vuelve al paso que quieras, haz el cambio y genera otra vez en el paso 4.
- **¿Vas a hacer otro lote?** Usa **Empezar de nuevo** para limpiar los archivos y las conexiones.

---

[← Paso 4. Nombra y genera](04-nombra-y-genera.md) · [Índice](../manual-de-usuario.md) · [Glosario →](glosario.md)
