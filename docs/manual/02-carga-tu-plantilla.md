[← Paso 1. Carga tus datos](01-carga-tus-datos.md) · [Índice](../manual-de-usuario.md) · [Paso 3. Conecta los campos →](03-conecta-los-campos.md)

# Paso 2. Carga tu plantilla

En el panel de pasos se llama **Plantilla**. Aquí eliges el documento de Word que servirá de molde. Todos los documentos tendrán su diseño, y en cada uno las **etiquetas** se reemplazarán por los datos de una fila.

![Animación: la plantilla se arrastra a la ventana, aparecen las etiquetas resaltadas en azul y se hace clic en Siguiente](../../public/assets/guia/paso-2-cargar-plantilla.gif)

## Antes de empezar: escribe las etiquetas en Word

Una **etiqueta** es una palabra entre llaves que marca dónde va un dato. Escribe el documento en Word como siempre y, donde quieras un dato del Excel, escribe una etiqueta:

```text
Hola, {Nombre} (código {Documento}):

Este es el resumen del servicio de {Servicio}.
Valor total: {Valor_Total}
```

Al generar, cada etiqueta se reemplaza por el dato de la fila. El dato toma el formato del texto de la etiqueta: si `{Nombre}` está en negrita, el nombre sale en negrita.

### Reglas de las etiquetas

| Regla | Bien | Mal |
|---|---|---|
| Van entre llaves | `{Nombre}` | `[Nombre]`, `<Nombre>`, `$Nombre$` |
| Usan letras, números y guion bajo. Admiten tildes y ñ | `{Valor_Total}`, `{Año}` | `{Valor Total}`, `{Valor-Total}` |
| Sin espacios dentro de las llaves | `{Nombre}` | `{ Nombre }` |
| Mayúsculas y minúsculas cuentan | `{Nombre}` y `{nombre}` son dos etiquetas distintas | |
| Van en el **cuerpo** del documento, en texto o en tablas | Un párrafo o una celda de tabla | Solo en el encabezado o el pie de página |

Puedes usar varias etiquetas en un mismo párrafo y repetir la misma etiqueta en varios lugares: todas se llenan con el mismo dato.

> ¿No tienes una plantilla? Haz clic en **Descargar plantilla de ejemplo**, debajo de la zona de carga.

## Cómo hacerlo

1. Arrastra tu plantilla y suéltala en cualquier parte de la ventana. También puedes hacer clic en la zona que dice **Arrastra aquí tu plantilla Word** y elegirla.
2. Revisa lo que aparece:
   - Arriba, el **nombre del archivo** y cuántas etiquetas encontró, por ejemplo *6 etiquetas encontradas*.
   - Debajo, la **vista previa** de tu plantilla, con las etiquetas resaltadas:
     - **En azul:** la etiqueta se llenará con tus datos.
     - **En amarillo, con subrayado ondulado:** la etiqueta **no** se llenará. Mira la sección siguiente.
3. Si todas están en azul, haz clic en **Siguiente**.

La vista previa es aproximada: algunos detalles, como fuentes o márgenes, pueden verse distintos en Word. Se crea en tu navegador. Si no se puede mostrar, verás la lista de etiquetas y puedes continuar igual.

## Si una etiqueta aparece en amarillo

Una etiqueta amarilla no se llenará: tiene un espacio, un guion u otro signo no permitido, o solo está en el encabezado o el pie de página. Si continúas así, ese espacio quedará **vacío** en todos los documentos.

![Animación: la barra guía avisa que {Valor Total} no se llenará y la vista previa la muestra en amarillo; con Cambiar plantilla se carga la plantilla corregida y todas las etiquetas quedan en azul](../../public/assets/guia/paso-2-etiqueta-amarilla.gif)

1. Lee la barra guía, abajo, junto al escudo amarillo: dice cuáles etiquetas no se llenarán, por ejemplo `{Valor Total}`. Si son más de tres, nombra tres y cuenta las demás.
2. Abre la plantilla en Word, corrige la etiqueta (por ejemplo, `{Valor_Total}`) y guarda el archivo.
3. En DocuMapper, haz clic en **Cambiar plantilla** y elige el archivo corregido.
4. Comprueba que todas las etiquetas estén en azul.

## Botones y opciones de este paso

| Botón u opción | Dónde está | Para qué sirve |
|---|---|---|
| **Arrastra aquí tu plantilla Word** (zona de carga) | Centro, antes de cargar | Abre la ventana para elegir el archivo `.docx`. También recibe el archivo si lo sueltas encima. En el celular dice **Toca para elegir tu plantilla Word**. |
| **Descargar plantilla de ejemplo** | Debajo de la zona de carga | Descarga una plantilla con etiquetas que coinciden con el Excel de ejemplo |
| **Cambiar plantilla** | A la derecha del nombre del archivo, después de cargar | Reemplaza la plantilla por otra o por una versión corregida. Las conexiones del paso 3 se conservan para las etiquetas que siguen existiendo. |
| Vista previa | Centro, después de cargar | Muestra la plantilla con las etiquetas en azul o en amarillo. Desplázate dentro de ella para ver todas las páginas. |
| **Siguiente** | Barra guía | Te lleva al paso 3. Está **gris** mientras no cargues una plantilla, **verde** si todas las etiquetas están bien y **azul** si hay etiquetas amarillas. |
| **Atrás** | Barra guía | Vuelve al paso 1 |
| **Empezar de nuevo** | Barra guía | Borra todo y vuelve a empezar |

## Mensajes que puedes ver

| Mensaje | Qué significa | Qué hacer |
|---|---|---|
| «archivo» no es un Word .docx, y si es .doc, ábrelo en Word y guárdalo como .docx. | Elegiste otro tipo de archivo, o un Word antiguo `.doc` | En Word, usa **Archivo > Guardar como** y elige *Documento de Word (.docx)* |
| «archivo» pesa más de 25 MB, el máximo permitido. | La plantilla es demasiado grande, casi siempre por las imágenes | Comprime las imágenes en Word y guárdala de nuevo |
| No encontramos etiquetas en tu plantilla. | La plantilla no tiene ninguna palabra entre llaves con un formato válido | Escribe las etiquetas en el cuerpo del documento, por ejemplo `{Nombre}`, y vuelve a cargarla |
| No se llenará: `{…}` (en la barra guía) | Hay etiquetas mal escritas o que no están en el cuerpo del documento | Corrígelas en Word y usa **Cambiar plantilla** |
| No pudimos mostrar el documento, pero puedes continuar, estas son sus etiquetas: | La vista previa falló, pero las etiquetas se leyeron | Revisa la lista y continúa |

## Consejos

- **Usa en la plantilla los mismos nombres de las columnas.** Si la columna se llama `Ciudad` y la etiqueta `{Ciudad}`, el paso 3 las conecta solo. No importan las tildes, las mayúsculas, los espacios ni los guiones bajos: `{fecha_inicio}` se conecta con la columna `Fecha Inicio`.
- **Escribe cada etiqueta de corrido.** Si la corriges letra por letra, Word a veces la parte en pedazos con formatos distintos. Si una etiqueta da problemas, bórrala completa y escríbela de nuevo.
- **¿Necesitas un dato en el encabezado?** Ponlo en el cuerpo del documento: las etiquetas del encabezado y del pie de página no se llenan.

---

[← Paso 1. Carga tus datos](01-carga-tus-datos.md) · [Índice](../manual-de-usuario.md) · [Paso 3. Conecta los campos →](03-conecta-los-campos.md)
