#Manual de Usuario - docuMapper

## Tabla de Contenidos
1. [Introducción](#introducción)
2. [Requisitos del Sistema](#requisitos-del-sistema)
3. [Instalación y Configuración](#instalación-y-configuración)
4. [Interfaz Principal](#interfaz-principal)
5. [Paso 1: Cargar Excel](#paso-1-cargar-excel)
6. [Paso 2: Cargar Plantilla Word](#paso-2-cargar-plantilla-word)
7. [Paso 3: Mapear Campos](#paso-3-mapear-campos)
8. [Paso 4: Configurar Generación](#paso-4-configurar-generación)
9. [Paso 5: Descargar Documentos](#paso-5-descargar-documentos)
10. [Preguntas Frecuentes](#preguntas-frecuentes)
11. [Solución de Problemas](#solución-de-problemas)
12. [Consejos y Mejores Prácticas](#consejos-y-mejores-prácticas)

---

## Introducción

**docuMapper** es una herramienta que automatiza la generación masiva de documentos Word basada en datos de Excel. 

### ¿Para qué sirve?

- **Automatizar reportes**: Genera reportes individuales para cada fila de Excel
- **Documentos personalizados**: Cada documento se llena con los datos correspondientes
- **Ahorra tiempo**: En lugar de escribir 100 documentos uno por uno
- **Conserva formato**: Los estilos y formato de la plantilla Word se mantienen
- **Exporta múltiples formatos**: DOCX y PDF

### Ejemplo práctico:

Tienes un Excel con 50 vendedores y quieres generar 50 certificados de venta (uno por vendedor) usando una plantilla Word. En lugar de llenar cada uno manualmente, docuMapper:
1. Lee los datos del Excel
2. Lee la plantilla Word con espacios como `{nombre}`, `{monto}`, etc.
3. Reemplaza automáticamente cada campo
4. Genera 50 documentos en segundos

---

## Requisitos del Sistema

### Mínimos:
- **Windows 7** o superior (o macOS/Linux con Node.js)
- **2 GB RAM**
- **500 MB espacio libre** en disco

### Software requerido:
- **Node.js 18.12+** ([Descargar](https://nodejs.org/))
- **navegador web moderno** (Chrome, Firefox, Edge)

### Archivos necesarios:
- Hoja de cálculo: Excel (.xlsx, .xlsm, .xlsb, .xls), LibreOffice (.ods), Numbers (.numbers), CSV o TSV
- Plantilla Word (.docx)
---

## Instalación-y-configuración

Ingresa a https://documapper.onrender.com/

## Interfaz Principal

- **Panel de pasos**: muestra los 5 pasos y el avance de cada uno. En celular aparece arriba. Puedes volver a un paso anterior sin perder tus datos. Si un paso está bloqueado, haz clic en él para saber qué falta.
- **Barra inferior**: aparece al cargar el Excel y dice qué hacer ahora. Su botón azul ejecuta la siguiente acción.
- **Guía de uso**: se abre en la explicación del paso actual e incluye archivos de ejemplo con datos ficticios.
- **Empezar de nuevo**: pide confirmación antes de quitar los archivos y las conexiones de la app.

La app solo cambia de paso cuando tú lo decides o cuando termina de generar los documentos.

---

## Paso 1: Cargar Excel

### ¿Qué es este paso?
Cargas el archivo Excel que contiene los datos que se van a usar en los documentos.

### Requisitos del Excel:
**Formato**: .xlsx, .xlsm, .xlsb, .xls, .ods, .numbers, .csv o .tsv. Se lee la primera hoja.
**Estructura**:
- Primera fila = nombres de columnas, sin repetir
- Filas siguientes = datos

### Ejemplo de Excel correcto:

| Nombre | Monto | Fecha | Porcentaje |
|--------|-------|-------|-----------|
| Juan Pérez | 50000 | 2026-03-27 | 0.15 |
| María Gómez | 75000 | 2026-03-27 | 0.20 |
| Carlos López | 100000 | 2026-03-27 | 0.25 |

### Cómo subir el Excel:

1. Haz clic en la zona de carga o arrastra el archivo a cualquier parte de la ventana
2. Revisa las primeras filas en la tabla
3. Haz clic en **Continuar a la plantilla**

### ¿Qué detecta docuMapper?
- Nombres de columnas
- Número de filas
- **Formatos de celdas** (Moneda, Porcentaje, Miles)
- Tipos de datos

### Ejemplo de detección de formatos:

Si en tu Excel tienes:
- Columna "Monto" con formato **Moneda ($)** → docuMapper lo detecta
- Columna "Comisión" con formato **Porcentaje (%)** → docuMapper lo detecta
- Columna "Cantidad" con formato **Miles con separador** → docuMapper lo detecta

**Resultado después de cargar**: verás el nombre del archivo, la cantidad de filas y columnas, y una tabla con los primeros datos.

---

## Paso 2: Cargar Plantilla Word

### ¿Qué es este paso?
Cargas el archivo Word (.docx) que será la plantilla para generar todos los documentos.

### Requisitos de la Plantilla:
**Formato**: .docx (Word 2007+)
**Placeholders**: Variables en formato `{nombre_variable}`

### Cómo crear placeholders en Word:

1. Abre tu documento en Microsoft Word
2. Escribe normalmente el contenido
3. Donde quieras un valor dinámico, escribe entre llaves:
   ```
   Certifico que {nombre} ha completado el curso
   y obtuvo una calificación de {calificacion}
   ```

4. Guarda como `.docx`

### Ejemplo de plantilla:

```
=====================================
CERTIFICADO DE VENTA
=====================================

Fecha: {fecha}

Vendedor: {nombre}
Empresa: {empresa}
Región: {region}

Monto Total: {monto}
Comisión: {comision}

Porcentaje de Venta: {porcentaje}

Autorizado por: _________________
```

### Características de los placeholders:

En la app, los placeholders se llaman **etiquetas**.

- Deben estar en el cuerpo del documento, en texto o tablas. Si una etiqueta está solo en el encabezado o el pie de página, no se detecta y queda vacía
- Puedes usar varias en el mismo párrafo: `{nombre} vendió {cantidad} unidades por {monto}`
- Distinguen mayúsculas y minúsculas: `{Nombre}` y `{nombre}` son dos etiquetas distintas
- Usan letras, números y guion bajo, sin espacios: `{nombre_completo}`. Si escribes `{ nombre }`, queda vacía
- Admiten tildes y ñ

### Cómo subir la Plantilla:

1. Haz clic en **Elegir plantilla** o arrastra el archivo a cualquier parte de la ventana
2. Revisa la lista de etiquetas y la vista previa, que muestra el formato de tu plantilla:
   - **Azul**: la etiqueta se llenará con tus datos
   - **Amarillo con subrayado ondulado**: la etiqueta no se llenará. Corrígela en Word y vuelve a cargar la plantilla
3. Haz clic en **Continuar a la conexión**

La vista previa es aproximada: algunos detalles pueden verse distintos en Word. Se crea en tu navegador. Si no se puede mostrar, puedes continuar sin ella.

Si la plantilla no tiene etiquetas, la app te explicará cómo agregarlas.

---

## Paso 3: Mapear Campos

### ¿Qué es este paso?
**Mapeo** = conectar cada placeholder de Word con su columna correspondiente en Excel.

### Cómo mapear:

Cada etiqueta de Word aparece junto a una lista de columnas de Excel. Cuando las conectas, una línea las une.

1. **Revisa las sugerencias**: si una etiqueta y una columna tienen el mismo nombre, la app las conecta. No importan las tildes, las mayúsculas, los espacios ni los guiones bajos.
2. **Conecta las pendientes**: haz clic en **Ir al campo pendiente** y elige la columna correspondiente.
3. **Elige el formato**: esta opción aparece en las columnas con números.

### Opciones de Formato:

| Formato | Ejemplo | Cuándo usar |
|---------|---------|-----------|
| **Sin formato** | `1500.5` | Números simples, IDs, códigos |
| **Moneda ($)** | `$ 1.500,50` | Dinero, precios, montos |
| **Con separador** | `1.500,50` | Cantidades grandes sin símbolo |
| **Porcentaje (%)** | `25,00%` | Tasas, comisiones, descuentos |

### Detección Automática:

**docuMapper detecta automáticamente:**
- Si una columna tiene formato de Moneda en Excel → sugiere "Moneda ($)"
- Si tiene Porcentaje → sugiere "Porcentaje (%)"
- Si tiene Miles → sugiere "Con separador"

**Solo debes confirmar o cambiar si lo necesitas.**

### Vista Previa:

La vista previa siempre está visible y se actualiza con cada cambio. Muestra los datos que llevará cada documento, no su diseño.

1. Usa las flechas para revisar varios documentos
2. Busca **Quedará en blanco** para encontrar celdas vacías
3. Si todo está bien, haz clic en **Continuar a los nombres**

**Validación:** debes conectar todas las etiquetas para continuar. Las celdas vacías están permitidas.

---

## Paso 4: Configurar Generación

### ¿Qué es este paso?
Configuras opciones finales antes de generar los documentos masivamente.

### Opciones disponibles:

#### 1. **Prefijo del nombre de archivo** (opcional)
```
Ejemplo: "Informe_supervision"
Resultado: Informe_supervision_MAR_Juan_Pérez.docx
```

Usa esto para agrupar documentos por tipo (Reportes, Certificados, Facturas, etc.). Si lo dejas vacío, el nombre no lleva prefijo.

#### 2. **Mes** (opcional)
```
Opciones: ENE, FEB, MAR, ABR, MAY, JUN, JUL, AGO, SEP, OCT, NOV, DIC
```

Se incluye en el nombre del archivo para identificar por período. Si no eliges mes, el nombre no lo lleva.

#### 3. **Columna para nombre** (obligatoria)
```
Selecciona: ¿Cuál columna usa para el nombre individual?
Ejemplo: Si seleccionas "Nombre" → Informe_supervision_MAR_Juan_Pérez.docx
```

Esto personaliza cada archivo con el nombre del registro (vendedor, cliente, etc.)

### Patrón de nombres:

```
[Prefijo]_[Mes]_[Valor de Columna].docx

Ejemplos:
- Certificado_MAR_Juan_Pérez.docx
- Reportes_MAR_María_López.docx
- Facturas_ABR_Tech_Solutions.docx
```

### Antes de generar:

- Revisa los ejemplos de nombres de archivo.
- La app elige la primera columna sin datos vacíos ni nombres repetidos. Puedes cambiarla.
- **Si aparece un aviso de nombres repetidos, elige otra columna.** Si dos documentos tienen el mismo nombre, solo se conserva el último.

Cuando todo esté bien, haz clic en **Generar**. Si después cambias algo, tendrás que generar los documentos otra vez. No hace falta volver a cargar los archivos.

---

## Paso 5: Descargar Documentos

### ¿Qué sucede aquí?
Se muestran los documentos generados y tienes opciones para descargarlos.

### Opciones de Descarga:

- **ZIP en Word**: descarga un ZIP con los archivos .docx.
- **ZIP en PDF**: convierte los documentos y descarga un ZIP. Para hacerlo, se envían a ConvertAPI, un servicio externo.
- **Descargar**: descarga un solo documento de Word. Si hay 8 o más, puedes buscarlo por nombre.

### Tiempo de descarga:

- **DOCX individual**: < 5 segundos
- **ZIP de 10 DOCX**: < 10 segundos
- **Conversión a PDF**: 10-30 segundos por documento

### Ubicación de descargas:

Los archivos se descargan a tu carpeta estándar de descargas:
- Windows: `C:\Users\[TuUsuario]\Downloads\`
- macOS: `/Users/[TuUsuario]/Downloads/`
- Linux: `~/Downloads/`

### Tus archivos no salen de tu equipo:

docuMapper lee tu hoja de cálculo y tu plantilla, genera los documentos y arma el ZIP **en tu navegador**. Para los documentos de Word no se envía ningún archivo al servidor, y nada queda guardado cuando cierras la página.

La única excepción es el PDF: para crearlo, cada documento se envía a ConvertAPI, un servicio externo fuera de Colombia, sin su nombre real. Antes de cada envío, la app te pide confirmación. ConvertAPI lo convierte sin guardarlo, según su documentación, y nuestro servidor no conserva copias.

Antes de cargar tu primer archivo, la app te muestra el **aviso de privacidad** y te pide aceptarlo con una casilla. Tu aceptación se guarda solo en tu navegador, y puedes leer el aviso o retirarla desde el enlace del paso 1.

Si en el aviso marcas la casilla opcional **Guardar mi avance**, tu navegador recuerda la hoja de cálculo, la plantilla, las conexiones y los nombres hasta por 8 horas: si recargas o cierras la página, retomas donde ibas. Los documentos generados no se guardan; se vuelven a generar en segundos. El avance se borra con **Empezar de nuevo** o al desmarcar la casilla. La [política de tratamiento de datos](https://documapper.onrender.com/privacidad.html) completa está en la barra lateral, en los créditos (en celular) y en la guía de uso, y se abre en otra pestaña para no perder tu trabajo.

La página tampoco descarga nada de otros sitios: estilos, íconos, fuentes y librerías se sirven desde DocuMapper, así que ningún proveedor externo recibe tu IP solo por abrirla.

Cada archivo puede pesar hasta **25 MB**.

---

## Preguntas Frecuentes

### P: ¿Puedo generar PDF directamente?
**R:** No, primero genera DOCX, luego puedes convertir a PDF en el Paso 5. Los DOCX se preservan para esta opción.

### P: ¿Cuántos documentos puedo generar?
**R:** Teóricamente ilimitado, pero se recomienda:
- Bueno: 10-100 documentos
- Aceptable: 100-500 documentos
- Considerar dividir: 500+ documentos

### P: ¿Qué pasa si tengo un placeholder que no mapeo?
**R:** El sistema no te deja avanzar. Debes mapear todos los placeholders de la plantilla Word.

### P: ¿Puedo cambiar la plantilla Word a mitad del proceso?
**R:** Sí, regresa al Paso 2 y haz clic en **Cambiar plantilla**. Se conservan las conexiones de las etiquetas que siguen existiendo.

### P: ¿Qué pasa si una celda Excel está vacía?
**R:** El placeholder correspondiente quedará en blanco en el documento.

### P: ¿Soporta Excel con múltiples hojas?
**R:** Solo usa la **primera hoja** del libro. Si tus datos están en otra hoja, copia a la primera antes de cargar.

### P: ¿Puedo usar columnas con fórmulas?
**R:** Sí, Excel calcula la fórmula y docuMapper usa el resultado. Se detectan correctamente los formatos.

### P: ¿Qué formatos de Excel se detectan?
**R:**
- Moneda ($, €, £, ¥)
- Porcentaje (%)
- Miles (#,##0)
- Fechas
- Números normales

### P: ¿Puedo usar caracteres especiales en placeholders?
**R:** No, solo letras, números, guiones bajos y acentos: `{nombre_completo}`, `{monto_venta}`

### P: ¿Cuánto espacio ocupa cada documento?
**R:** Depende de la plantilla, típicamente 50-200 KB por DOCX.

---

## Solución de Problemas

### Problema: "No se cargó ningún archivo"

**Causas:**
- El archivo no es Excel válido
- Formato no soportado (por ejemplo, un PDF o una imagen)
- El archivo está protegido con contraseña o dañado

**Solución:**
1. Abre el archivo en Excel o LibreOffice y quítale la contraseña si tiene
2. Guárdalo como .xlsx, .ods o .csv
3. Intenta cargar de nuevo

---

### Problema: "El Excel no tiene encabezados"

**Causas:**
- La primera fila está vacía
- Los datos comienzan en una fila diferente

**Solución:**
```
Incorrecto:
   [Fila 1: vacía]
   [Fila 2: nombres]
   [Fila 3: datos]

Correcto:
   [Fila 1: nombres]
   [Fila 2: datos]
   [Fila 3: datos]
```

---

### Problema: "No se encontraron placeholders en Word"

**Causas:**
- El archivo no es Word válido (.docx)
- Los placeholders tienen formato incorrecto

**Solución:**

Verifica los placeholders en tu plantilla:
```
 Incorrecto:
   - $nombre$
   - [nombre]
   - <nombre>
   - nombre

Correcto:
   - {nombre}
   - {nombre_completo}
```

---

### Problema: "No se puede encontrar la columna en Excel"

**Causas:**
- El nombre de la columna en Excel tiene espacios o caracteres diferentes
- Mayúsculas/minúsculas diferentes

**Solución:**

Verifica que el nombre en Excel coincida exactamente (incluye espacios):

```
Si tu columna se llama "Nombre Completo" en Excel,
selecciona exactamente "Nombre Completo" en el mapeo
(no "Nombre", ni "nombre_completo")
```

---

### Problema: Los formatos de Excel no aparecen en Paso 3

**Causas:**
- La columna no tiene datos en las primeras 5 filas
- El formato no fue guardado correctamente

**Solución:**
1. Asegúrate de que la columna tenga valores en al menos las primeras 5 filas
2. Guarda el Excel y recarga

---

### Problema: Los documentos generados están vacíos

**Causas:**
- Los placeholders en Word no coinciden exactamente
- Formato incorrecto de placeholders

**Solución:**
1. Revisa los nombres en el mapeo (Paso 3)
2. Verifica que en Word estén escritos exactamente igual
3. Elimina espacios innecesarios

---

### Problema: "Error al generar documentos"

**Causas:**
- Poca memoria disponible en el equipo o el celular
- Archivo Word corrupto

**Solución:**
1. Cierra otras pestañas y vuelve a generar
2. Intenta con números menores de documentos
3. Verifica que la plantilla Word se abre correctamente

---

### Problema: Los PDFs no se descargan

**Causas:**
- API de ConvertAPI no está configurada en el servidor (`CONVERT_API_SECRET`)
- No hay conexión a internet

**Solución:**
1. Revisa tu conexión y vuelve a intentarlo
2. Si sigue fallando, descarga los documentos en Word

---

## Consejos y Mejores Prácticas

### Preparación de Excel

**1. Estructura clara:**
```
 BUENO:
   | Nombre | Monto | Fecha |
   |--------|-------|-------|
   | Juan   | 1000  | fecha |

 MALO:
   | NOMBRE | monto | FECHA |
   |--------|-------|-------|
   |        | 1000  | fecha |  (Primera fila parcial)
```

**2. Formatos de datos:**
- Moneda: Aplica formato `$` en Excel
- Porcentaje: Aplica formato `%` en Excel
- Fechas: Usa formato `DD/MM/YYYY`

**3. Evita:**
- Espacios en blanco al inicio/final de celdas
- Saltos de línea dentro de celdas
-  Caracteres especiales (excepto acentos, ñ)

---

###  Creación de Plantillas Word

**1. Estructura clara:**
```
 BUENO:
   Certifico que {nombre} ha vendido {cantidad} unidades
   por un monto de {monto}

 MALO:
   cert... que {nombre}, quien vendio {cantidad} unidades
   por monto de {monto}  (espacios/acentos inconsistentes)
```

**2. Nombres de placeholders:**
- Usa nombres descriptivos: `{nombre_cliente}`, `{monto_total}`
- Evita: `{x}`, `{dato1}`, `{var}`
- Mantén consistencia: `{nombre}` no `{Nombre}`

**3. Formato y estilos:**
- Los estilos Word se conservan
- Los placeholders heredan el formato del texto
- Usa etiquetas de título, párrafo, tabla normalmente

**4. Placeholders en tablas:**
```
 Funciona:
   | Concepto      | Valor      |
   |-------|-----------|
   | Total | {monto}   |

 Evita:
   | Concepto      | Valor      |
   |-------|-----------|
   | Tot{al} | {mont}o   |  (fragmentado)
```

---

### Optimización

**Para generar rápidamente:**
1. Mantén Excel con datos limpios
2. Cada archivo puede pesar hasta 25 MB
3. Genera en lotes pequeños (50-100) si es posible
4. Ten suficiente espacio en disco

**Para mejor calidad:**
1. Prueba primero con 1-2 documentos
2. Revisa el formato en el PDF antes de mass-producir
3. Mantén backups de tu plantilla

---

### Flujo Recomendado

```
1. ✓ Prepara Excel (datos limpios)
   ↓
2. ✓ Crea plantilla Word (placeholders claros)
   ↓
3. ✓ Prueba con 1 fila (Paso 1-5)
   ↓
4. ✓ Verifica el documento generado
   ↓
5. ✓ Si todo OK, regresa a Paso 1 y carga completo
   ↓
6. ✓ Genera masivamente
```

---

### Límites Recomendados

| Cantidad | Tiempo Estimado | Recomendación |
|----------|-----------------|---------------|
| 1-10 | < 1 min | Prueba |
| 10-50 | 1-3 min | Pequeño lote |
| 50-100 | 3-5 min | Lote normal |
| 100-500 | 5-15 min | Lote grande |
| 500+ | 15+ min | Considerar dividir |

---

### Casos de Uso Comunes

#### Certificados de Capacitación
```
Excel: | Nombres | Fecha | Curso | Calificación |
Word:  Certifico que {nombre} completó {curso}
       con calificación de {calificacion} el {fecha}
```

#### Facturas Masivas
```
Excel: | Cliente | Monto | IVA | Total |
Word:  Factura a {cliente}
       Subtotal: {monto}
       IVA: {iva}
       Total: {total}
```

#### Órdenes de Compra
```
Excel: | Proveedor | Cantidad | Producto | Precio |
Word:  Orden de Compra
       Proveedor: {proveedor}
       Producto: {producto}
       Cantidad: {cantidad}
       Total: {precio}
```

#### Reportes de Ventas
```
Excel: | Vendedor | Mes | Ventas | Comisión | Meta |
Word:  Reporte de {vendedor} - {mes}
       Ventas: {ventas}
       Comisión: {comision}
       Meta alcanzada: {meta_pct}%
```

---

## Contacto y Soporte

Si experimentas problemas no cubiertos en este manual:

1. **Verifica la configuración** de archivos Excel/Word
2. **Limpia navegador**: Ctrl+Shift+Delete (caché)

---

**Versión**: 2.0  
**Última actualización**: Noviembre 2026  
**Licencia**: Uso interno
