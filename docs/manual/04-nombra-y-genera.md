[← Paso 3. Conecta los campos](03-conecta-los-campos.md) · [Índice](../manual-de-usuario.md) · [Paso 5. Descarga tus documentos →](05-descarga-tus-documentos.md)

# Paso 4. Nombra y genera

En el panel de pasos se llama **Nombres**. Aquí decides cómo se llamarán los archivos y generas los documentos.

![Animación: se escribe Servicio como texto inicial, se elige el mes Enero, la columna Ciudad muestra un aviso de nombres repetidos debajo del Explorador, se cambia a Nombre y se hace clic en Generar](../../public/assets/guia/paso-4-nombrar-y-generar.gif)

## Cómo se arma el nombre de cada archivo

El nombre une tres partes con guion bajo:

```text
[texto inicial]_[mes]_[dato de la columna].docx
```

| Texto inicial | Mes | Columna | Nombre del archivo |
|---|---|---|---|
| `Servicio` | Enero | `Nombre` | `Servicio_ENE_Ana_Ejemplo.docx` |
| *(vacío)* | Marzo | `Documento` | `MAR_DEMO001.docx` |
| `Certificado` | *(sin mes)* | `Nombre` | `Certificado_Ana_Ejemplo.docx` |

El texto inicial y el mes son opcionales: si los dejas vacíos, el nombre no los lleva. La columna es obligatoria.

Del dato de la columna se cambian los espacios por guion bajo y se quitan los signos, como guiones, puntos o comas: `DEMO-001` queda `DEMO001`. Se conservan las letras, las tildes, la ñ y los números, hasta 50 caracteres. Si la celda está vacía, el archivo se llama `doc_` seguido del número del registro, por ejemplo `doc_3.docx`.

## Cómo hacerlo

1. **Escribe el texto inicial** (opcional), por ejemplo `Informe_supervision`. Agrupa tus documentos por tipo.
2. **Elige el mes** (opcional). Se agrega abreviado: `ENE`, `FEB`, `MAR`…
3. **Elige la columna que distingue cada archivo** (obligatoria). Elige un dato que no se repita, como un nombre completo, una cédula o un código.
4. **Revisa la ventana *Así se llamarán tus Archivos*.** Está debajo del formulario: desplázate para verla completa. Imita el Explorador de archivos y muestra los primeros nombres, como quedarán en tu carpeta de descargas. Se actualiza mientras escribes.
5. Si abajo dice **Todo listo para generar**, haz clic en **Generar**.

Mientras se generan, la barra guía muestra el avance, por ejemplo *Generando 3 de 8 documentos*. No cierres la ventana. Al terminar, DocuMapper abre el paso 5.

## Si los nombres se repiten

Si dos filas tienen el mismo dato en la columna elegida, sus archivos se llamarían igual y **solo se conservaría el último**. DocuMapper te avisa de dos formas:

- Debajo del Explorador, en amarillo: *Perderás 4 de tus 8 documentos, por favor elige otra columna.*
- En la barra guía: **Hay nombres de archivo repetidos**.

Para resolverlo, elige otra columna, o una con datos que no se repitan. Para comparar los nombres no importan las mayúsculas, porque Windows tampoco las distingue: `Ana.docx` y `ana.docx` cuentan como el mismo nombre.

## Botones y opciones de este paso

| Botón u opción | Dónde está | Para qué sirve |
|---|---|---|
| **¿Con qué texto empieza el nombre?** | Primer campo del formulario | Agrega un texto al inicio de todos los nombres. Acepta hasta 80 caracteres. Si escribes signos que Windows no permite (`\ / : * ? " < > \| # %`), DocuMapper los quita y te avisa debajo. |
| **¿De qué mes son?** | Segundo campo | Agrega el mes abreviado. **Selecciona mes** significa que el nombre no lleva mes. |
| **¿Qué columna distingue cada archivo?** \* | Tercer campo | Elige la columna que pone el dato final del nombre. Es obligatoria: mientras no la elijas, **Generar** está apagado. |
| **Así se llamarán tus Archivos** | Debajo del formulario | Muestra los primeros cuatro nombres, cuántos más hay y el total de elementos. Solo sirve para revisar; no se puede hacer clic en los nombres. |
| **Generar** | Barra guía | Crea todos los documentos en tu navegador y abre el paso 5 |
| **Atrás** | Barra guía | Vuelve al paso 3 |
| **Empezar de nuevo** | Barra guía | Borra todo y vuelve a empezar |

## Mensajes de la barra guía

| Mensaje | Color | Qué significa | El botón **Generar** |
|---|---|---|---|
| **Rellena los campos obligatorios** | Rojo, con una mano que señala arriba | Falta elegir la columna | Gris, apagado |
| **Hay nombres de archivo repetidos** | Amarillo | Algunos documentos se perderían | Azul: puedes generar, pero perderás los repetidos |
| **Todo listo para generar** | Verde | Todo está bien | Verde |
| **Hiciste cambios: genera los documentos otra vez** | Verde | Cambiaste algo después de generar | Verde: genera de nuevo para que los documentos tengan tus cambios |
| **Hay un problema por resolver** — No se pudo generar ningún documento… | Rojo | La plantilla tiene un problema | Abre la plantilla en Word, revisa las etiquetas y vuelve a cargarla en el paso 2 |

## Consejos

- **Usa guion bajo en el texto inicial**, en lugar de espacios: `Informe_supervision` y no `Informe supervision`.
- **Si cambias algo después de generar**, en cualquier paso, vuelve aquí y haz clic en **Generar**. No hace falta volver a cargar los archivos.
- **Para lotes muy grandes**, de más de 500 documentos, conviene dividir el Excel en partes.

---

[← Paso 3. Conecta los campos](03-conecta-los-campos.md) · [Índice](../manual-de-usuario.md) · [Paso 5. Descarga tus documentos →](05-descarga-tus-documentos.md)
