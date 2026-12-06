[← Conoce la pantalla](00-conoce-la-pantalla.md) · [Índice](../manual-de-usuario.md) · [Paso 2. Carga tu plantilla →](02-carga-tu-plantilla.md)

# Paso 1. Carga tus datos

En el panel de pasos se llama **Datos**. Aquí eliges la hoja de cálculo con la información de tus documentos. **Cada fila será un documento.**

![Animación: clic en la zona de carga, aceptación del aviso de privacidad, elección del archivo, revisión de la tabla y clic en Siguiente](../../public/assets/guia/paso-1-cargar-datos.gif)

## Antes de empezar: prepara tu hoja de cálculo

| Regla | Ejemplo |
|---|---|
| La **fila 1** lleva los nombres de las columnas | `Nombre`, `Ciudad`, `Valor` |
| **Desde la fila 2**, cada fila es un documento | 8 filas con datos dan 8 documentos |
| Los datos van en la **primera hoja** del libro | Si están en otra hoja, cópialos a la primera |
| Cada columna tiene un **nombre distinto** | No repitas `Fecha` en dos columnas |
| Sin celdas combinadas en la fila 1 | Una columna, un nombre |

Así se ve una hoja correcta:

| Nombre | Documento | Ciudad | Servicio | Valor | Fecha |
|---|---|---|---|---|---|
| Ana Ejemplo | DEMO-001 | Bogotá | Diseño gráfico | 850000 | 05/01/2026 |
| Bruno Muestra | DEMO-002 | Medellín | Capacitación | 975000 | 06/01/2026 |

Además, ten en cuenta:

- **Las celdas vacías están permitidas.** En el documento, ese espacio queda en blanco.
- **Las filas totalmente vacías se saltan**: no producen documentos en blanco.
- **Una columna sin nombre en la fila 1 no se lee**, aunque tenga datos.
- **Las fechas** con formato de fecha en Excel se escriben como día/mes/año corto: `05/01/26`.
- **Los números** se pueden dejar sin formato. En el [paso 3](03-conecta-los-campos.md) eliges si se muestran como moneda, con separador de miles o como porcentaje. Si ya tienen ese formato en Excel, DocuMapper lo detecta y lo propone.
- **Las fórmulas** funcionan: se usa el resultado que Excel guardó en el archivo.
- **Los archivos con contraseña** no se pueden leer. Quítasela antes de cargarlo.

> ¿No tienes un archivo a mano? Haz clic en **Descargar Excel de ejemplo**, debajo de la zona de carga.

## Cómo hacerlo

1. Haz clic en la zona que dice **Arrastra aquí tu Excel**. También puedes arrastrar el archivo y soltarlo en cualquier parte de la ventana.
2. **Solo la primera vez:** se abre el aviso de privacidad. Léelo, marca la casilla de aceptación y haz clic en **Aceptar y continuar**. Si quieres que el navegador recuerde tu trabajo hasta por 8 horas, marca también la casilla opcional **Guardar mi avance**.
3. Elige el archivo en tu equipo.
4. Revisa lo que aparece:
   - Arriba, el **nombre del archivo** y cuántas filas y columnas tiene, por ejemplo *8 filas y 6 columnas*.
   - Debajo, la tabla **Tus datos**, con todas las filas. Si son muchas, desplázate dentro de la tabla.
   - Las celdas vacías dicen **Vacío**. Los textos muy largos se cortan con «…»: pasa el puntero por encima para leerlos completos.
5. Si todo se ve bien, haz clic en **Siguiente**.

## Botones y opciones de este paso

| Botón u opción | Dónde está | Para qué sirve |
|---|---|---|
| **Arrastra aquí tu Excel** (zona de carga) | Centro, antes de cargar | Abre la ventana para elegir el archivo. También recibe el archivo si lo sueltas encima. En el celular dice **Toca para elegir tu Excel**. |
| **Descargar Excel de ejemplo** | Debajo de la zona de carga | Descarga una hoja con datos ficticios para practicar |
| **Leer el aviso de privacidad** | Al final, debajo del ejemplo | Abre el aviso para leerlo. No carga ningún archivo. Si ya lo aceptaste, desde ahí puedes cambiar la casilla del avance guardado o retirar tu aceptación. |
| **Aceptar y continuar** | En el aviso de privacidad | Guarda tu aceptación y abre la ventana para elegir el archivo. Se activa al marcar la casilla obligatoria. |
| **Cambiar Excel** | A la derecha del nombre del archivo, después de cargar | Reemplaza la hoja por otra. Las conexiones del paso 3 se conservan si la columna sigue existiendo. Si ya habías generado, tendrás que generar otra vez. |
| **Siguiente** (verde) | Barra guía, abajo a la derecha | Te lleva al paso 2 |
| **Empezar de nuevo** | Barra guía | Borra todo y vuelve a empezar. Ver [Conoce la pantalla](00-conoce-la-pantalla.md#la-ventana-empezar-de-nuevo). |

## Mensajes que puedes ver

Los errores aparecen en la barra guía, con el título **Hay un problema por resolver**.

| Mensaje | Qué significa | Qué hacer |
|---|---|---|
| «archivo» no es una hoja de cálculo. Usa un archivo .xlsx, .xls, .ods o .csv. | Elegiste otro tipo de archivo, como un PDF o una imagen | Elige la hoja de cálculo |
| «archivo» pesa más de 25 MB, el máximo permitido. | El archivo es demasiado grande | Quita hojas o columnas que no uses, o divide los datos en dos archivos |
| No pudimos leer este archivo. Revisa que sea una hoja de cálculo válida y que no tenga contraseña. | El archivo está dañado o protegido con contraseña | Ábrelo en Excel, quítale la contraseña y guárdalo de nuevo |
| No encontramos los nombres de las columnas. Escríbelos en la fila 1 de la primera hoja y vuelve a cargar el Excel. | La fila 1 de la primera hoja está vacía | Escribe los nombres en la fila 1 y vuelve a cargarlo |
| Tu Excel tiene columnas, pero no datos. | Solo está la fila de los nombres | Agrega al menos una fila de datos debajo |
| Hay columnas con el mismo nombre (…). Solo se usará la última de cada una. | Dos columnas tienen el mismo nombre | Si necesitas las dos, cámbiale el nombre a una y haz clic en **Cambiar Excel** |
| No pudimos abrir «archivo». Si lo cambiaste o lo moviste después de elegirlo, vuelve a cargarlo. | El archivo cambió de lugar mientras se leía | Vuelve a elegirlo |

## Consejos

- **Prueba primero con pocas filas.** Copia dos o tres filas a otro archivo, haz el recorrido completo y revisa el resultado. Después carga el archivo completo.
- **Escribe nombres de columna claros**, como `Nombre_Completo` o `Valor_Total`. Si escribes en la plantilla las etiquetas con los mismos nombres, el paso 3 las conecta solo.
- **Quita los espacios de más** al inicio o al final de las celdas: aparecen tal cual en el documento.

---

[← Conoce la pantalla](00-conoce-la-pantalla.md) · [Índice](../manual-de-usuario.md) · [Paso 2. Carga tu plantilla →](02-carga-tu-plantilla.md)
