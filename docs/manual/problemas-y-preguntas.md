[← Glosario](glosario.md) · [Índice del manual](../manual-de-usuario.md)

# Problemas y preguntas frecuentes

- [Si el resultado no es el que esperabas](#si-el-resultado-no-es-el-que-esperabas)
- [Mensajes de error, paso por paso](#mensajes-de-error-paso-por-paso)
- [Preguntas frecuentes](#preguntas-frecuentes)

Cuando algo sale mal, la barra guía de abajo muestra **Hay un problema por resolver** y, debajo, qué pasó y qué hacer. Busca ese texto en esta página.

---

## Si el resultado no es el que esperabas

| Lo que pasa | Por qué pasa | Qué hacer |
|---|---|---|
| Un dato no aparece en el documento: queda un espacio vacío | La etiqueta estaba en amarillo en el paso 2, está en el encabezado o el pie de página, o la celda de esa fila está vacía | Revisa la vista previa del paso 2 y la del paso 3. Corrige la etiqueta en Word o llena la celda en Excel, vuelve a cargar el archivo y genera otra vez. |
| En lugar de la fecha sale un número, como `46027` | La celda no tiene formato de fecha en Excel | En Excel, selecciona la columna, dale formato de **Fecha**, guarda y usa **Cambiar Excel** |
| Un número sale sin puntos de miles, como `850000` | El formato del paso 3 es **Como está en Excel** | En el paso 3, cambia el formato a **Moneda** o **Miles** y genera otra vez |
| Un código o una cédula sale con puntos, como `1.020.304` | El formato del paso 3 es **Miles** o **Moneda** | Cámbialo a **Como está en Excel** |
| Hay menos documentos que filas | Había nombres de archivo repetidos, alguna fila falló al generarse o había filas totalmente vacías | Lee el aviso amarillo de arriba en el paso 5. Si hay nombres repetidos, elige otra columna en el paso 4. |
| El ZIP no trae todos los documentos | Varios documentos se llamaban igual y solo quedó el último | En el paso 4, elige una columna sin datos repetidos y genera otra vez |
| Cambié algo, pero los documentos siguen iguales | Los cambios se aplican al generar | Vuelve al paso 4 y haz clic en **Generar** |
| La vista previa se ve un poco distinta a Word | La vista previa es aproximada | Abre un documento descargado en Word para comprobar el diseño final |
| No se abre la ventana para elegir el archivo | Cerraste el aviso de privacidad sin aceptarlo | Vuelve a hacer clic en la zona de carga, marca la casilla de aceptación y haz clic en **Aceptar y continuar** |
| No encuentro la descarga | El navegador la guardó en *Descargas* o pidió permiso | Revisa tu carpeta de *Descargas*. Si descargas varios documentos uno por uno, el navegador puede preguntar si permites descargar varios archivos: acepta. |
| Cerré la página y perdí mi trabajo | No estaba activado **Guardar mi avance** | [Borra los datos de este navegador](00-conoce-la-pantalla.md#si-ya-lo-aceptaste) y, al cargar de nuevo un archivo, marca esa casilla en el aviso. Los documentos generados nunca se guardan: descárgalos antes de cerrar. |
| Un paso del panel no se abre | Está bloqueado hasta completar los anteriores | Haz clic en él: un aviso te dice qué falta |

---

## Mensajes de error, paso por paso

### Paso 1. Datos

| Mensaje | Qué hacer |
|---|---|
| «archivo» no es una hoja de cálculo, usa un archivo .xlsx, .xls, .ods o .csv. | Elige la hoja de cálculo, no otro tipo de archivo |
| «archivo» pesa más de 25 MB, el máximo permitido. | Quita hojas o columnas que no uses, o divide los datos |
| No pudimos leer este archivo, revisa que sea una hoja de cálculo válida y que no tenga contraseña. | Ábrelo en Excel, quítale la contraseña y guárdalo de nuevo |
| No encontramos los nombres de las columnas, escríbelos en la fila 1 de la primera hoja y vuelve a cargar el Excel. | Escribe los nombres en la fila 1 de la primera hoja |
| Tu Excel tiene columnas pero no datos, agrega al menos una fila debajo de los nombres y vuelve a cargarlo. | Agrega filas con datos |
| Hay columnas con el mismo nombre (…), así que solo se usará la última de cada una. | Si necesitas todas, cámbiales el nombre y usa **Cambiar Excel** |
| No pudimos abrir «archivo», y si lo cambiaste o lo moviste después de elegirlo, vuelve a cargarlo. | Vuelve a elegir el archivo |

Más detalles en el [paso 1](01-carga-tus-datos.md#mensajes-que-puedes-ver).

### Paso 2. Plantilla

| Mensaje | Qué hacer |
|---|---|
| «archivo» no es un Word .docx, y si es .doc, ábrelo en Word y guárdalo como .docx. | En Word, **Archivo > Guardar como** y elige *Documento de Word (.docx)* |
| «archivo» pesa más de 25 MB, el máximo permitido. | Comprime las imágenes de la plantilla en Word |
| No encontramos etiquetas en tu plantilla, escríbelas entre llaves en el cuerpo del documento, por ejemplo {Nombre}, y vuelve a cargarla. | Escribe al menos una etiqueta válida en el cuerpo del documento |
| **No se llenará:** `{…}` | Corrige en Word las etiquetas amarillas y usa **Cambiar plantilla** |
| No pudimos mostrar el documento, pero puedes continuar, estas son sus etiquetas: | Revisa la lista de etiquetas y continúa |

Más detalles en el [paso 2](02-carga-tu-plantilla.md#mensajes-que-puedes-ver).

### Paso 3. Conexión

| Mensaje | Qué hacer |
|---|---|
| N documentos tendrán este espacio en blanco. | No es un error: esa columna tiene celdas vacías. Llénalas en Excel si no quieres espacios vacíos. |
| Primero conecta N campos pendientes. | Usa **Ir al campo pendiente** y elige la columna de cada etiqueta |

### Paso 4. Nombres

| Mensaje | Qué hacer |
|---|---|
| **Rellena los campos obligatorios** | Elige la columna en **¿Qué columna distingue cada archivo?** |
| **Hay nombres de archivo repetidos.** Perderás N de tus M documentos, por favor elige otra columna. | Elige una columna sin datos repetidos |
| Quitaremos los caracteres que no se pueden usar en el nombre, así que revisa el resultado. | No es un error: revisa el nombre en el Explorador |
| No se pudo generar ningún documento, así que abre la plantilla en Word, revisa las etiquetas y vuelve a cargarla. | Abre la plantilla en Word, borra y vuelve a escribir las etiquetas, guárdala y usa **Cambiar plantilla** |

### Paso 5. Descarga

| Mensaje | Qué hacer |
|---|---|
| No se pudieron generar los documentos de estos registros: … | Revisa esas filas en el Excel. El registro 1 es la primera fila con datos. |
| N documentos se reemplazaron por tener el mismo nombre que otro. | En el paso 4, elige otra columna y genera otra vez |
| No pudimos mostrar este documento, pero puedes descargarlo para abrirlo en Word. | Descárgalo: el documento está bien, solo falló la vista previa |
| El ZIP sería demasiado grande, así que genera los documentos en lotes más pequeños. | Divide el Excel en partes y genera cada una por separado |
| No pudimos conectar con el servidor, revisa tu conexión e inténtalo de nuevo. | Revisa tu conexión a internet y vuelve a intentar el PDF |
| La conversión a PDF no está disponible en este momento. | Descarga en Word y vuelve a intentar el PDF más tarde |
| No se pudo convertir a PDF, espera un momento e inténtalo de nuevo. | Espera un momento y vuelve a intentarlo. Si sigue fallando, descarga en Word. |
| Acepta el aviso de privacidad vigente antes de convertir a PDF, y si lo acabas de aceptar, recarga la página. | Recarga la página. Si te pide el aviso, acéptalo. |
| El archivo supera el máximo de 25 MB. | Ese documento es muy pesado para convertirlo. Reduce las imágenes de la plantilla. |
| Ocurrió un error inesperado, inténtalo de nuevo. | Vuelve a intentar el PDF. Si se repite, recarga la página o descarga en Word. |

### En cualquier paso

| Mensaje | Qué hacer |
|---|---|
| Espera a que termine la tarea actual. | La aplicación está leyendo, generando o convirtiendo. Espera a que termine. |
| Está tardando un poco más, pero sigue en proceso, así que no cierres esta ventana. | No es un error: espera sin cerrar la página |

---

## Preguntas frecuentes

### ¿Cuánto cuesta?

Nada. DocuMapper es gratis y no pide registro.

### ¿Tengo que instalar algo?

No. Funciona en el navegador, en computador o en celular.

### ¿Mis archivos se suben a un servidor?

Para generar los documentos de Word, no: todo ocurre en tu navegador. La única excepción es el PDF: cada documento se envía a ConvertAPI sin su nombre real, y solo después de que lo confirmas. Lee la [política de tratamiento de datos](https://documapper.onrender.com/privacidad.html).

### ¿Puedo generar los PDF directamente?

Los documentos siempre se generan primero en Word. En el paso 5 eliges si los descargas en Word o los conviertes a PDF.

### ¿Cuántos documentos puedo generar?

No hay un límite fijo: depende de la memoria de tu equipo. Para lotes de más de 500 documentos, conviene dividir el Excel en partes.

### ¿Puedo cambiar la plantilla o el Excel a mitad del proceso?

Sí. Vuelve al paso 1 o al 2 y usa **Cambiar Excel** o **Cambiar plantilla**. Las conexiones se conservan para las etiquetas y columnas que siguen existiendo. Después, genera otra vez en el paso 4.

### ¿Qué pasa si una celda está vacía?

Ese espacio queda en blanco en el documento de esa fila. El paso 3 te avisa cuántos documentos tendrán espacios en blanco.

### ¿Puedo usar un Excel con varias hojas?

Sí, pero solo se lee la **primera hoja**. Si tus datos están en otra, muévela al primer lugar o copia los datos.

### ¿Puedo usar columnas con fórmulas?

Sí. DocuMapper usa el resultado que Excel guardó en el archivo.

### ¿Qué formatos de número reconoce?

Si en Excel la columna tiene formato de moneda (`$`, `€`, `£` o `¥`), de porcentaje o de miles, DocuMapper lo detecta y propone el formato equivalente en el paso 3. Ten en cuenta que el formato **Moneda** siempre escribe el signo de pesos (`$`).

### ¿Puedo poner una imagen o una firma distinta en cada documento?

Todavía no. Las imágenes de la plantilla salen iguales en todos los documentos.

### ¿Puedo hacer una tabla con un número distinto de filas en cada documento?

Todavía no. Cada fila del Excel produce un documento, así que no puede armar, por ejemplo, el detalle de compras de cada cliente.

### ¿Puedo poner etiquetas en el encabezado o el pie de página?

No: solo se llenan las que están en el cuerpo del documento.

### ¿Puedo retomar mi trabajo si cierro la página?

Sí, si marcaste **Guardar mi avance** en el aviso de privacidad. Tu navegador guarda el avance hasta por 8 horas. Los documentos generados no se guardan, pero se vuelven a generar en segundos.

### ¿Funciona sin internet?

Necesitas internet para abrir la página y para convertir a PDF. Una vez abierta, los documentos de Word se generan en tu navegador.

---

[← Glosario](glosario.md) · [Índice del manual](../manual-de-usuario.md)
