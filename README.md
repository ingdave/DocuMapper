<p align="center">
  <img src="public/assets/images/LOGO.png" alt="Logo de DocuMapper" width="160">
</p>

<h1 align="center">DocuMapper</h1>

<p align="center">
  Une tu Excel con una plantilla de Word y obtén un documento por cada fila.
</p>

<p align="center">
  <a href="https://documapper.onrender.com/"><strong>Probar DocuMapper</strong></a>
  ·
  <a href="docs/manual-de-usuario.md">Manual de usuario</a>
  ·
  <a href="https://documapper.onrender.com/privacidad.html">Política de tratamiento de datos</a>
</p>

---

## Contenido

1. [¿Qué es DocuMapper?](#qué-es-documapper)
2. [De dónde nace](#de-dónde-nace)
3. [Qué resuelve](#qué-resuelve)
4. [Cómo funciona](#cómo-funciona)
5. [Documentos compatibles](#documentos-compatibles)
6. [Arquitectura](#arquitectura)
7. [Stack tecnológico](#stack-tecnológico)
8. [Preguntas frecuentes](#preguntas-frecuentes)

---

## ¿Qué es DocuMapper?

DocuMapper es una aplicación web que genera documentos en lote. Recibe dos archivos: una hoja de cálculo con los datos y una plantilla de Word con espacios marcados entre llaves, como `{nombre}` o `{fecha}`. Con ellos crea un documento por cada fila del Excel: todos con el mismo formato y cada uno con sus propios datos.

Está pensada para quienes preparan informes, certificados o cartas que solo cambian en algunos datos. Funciona en el navegador, es gratis y no pide registro.

---

## De dónde nace

En el área administrativa de una organización hay documentos que se repiten cada mes: informes de supervisión, constancias, cartas y cuentas de cobro. El formato no cambia. Lo que cambia es el nombre de la persona, una fecha, un valor o un porcentaje.

Aun así, cada documento se hace a mano. Se abre la plantilla, se copian los datos desde Excel, se revisa que nada haya quedado mal, se guarda con el nombre correcto y se repite todo con el siguiente. Con diez documentos el trabajo es tedioso; con cien, puede ocupar una jornada entera.

DocuMapper nace de una pregunta sencilla: si los datos ya están en una hoja de cálculo y el formato ya está en una plantilla, ¿por qué hacer el resto a mano? La idea es automatizar ese trabajo repetitivo para que el equipo administrativo dedique su tiempo a revisar y decidir, no a copiar y pegar.

---

## Qué resuelve

El verdadero costo no está en el documento, sino en la espera. Cuando cada informe se arma a punta de copiar y pegar, el tiempo crece al mismo ritmo que la lista: si uno toma 5 minutos, cien se comen más de 8 horas, es decir, la jornada completa de una persona. DocuMapper le da la vuelta a esa ecuación. El esfuerzo se invierte una sola vez, al preparar la plantilla y conectar las columnas; a partir de ahí, el lote completo sale en segundos. En otras palabras, el equipo deja de trabajar para los documentos y los documentos empiezan a trabajar para el equipo.

|  | Documento por documento | Con DocuMapper |
|---|---|---|
| **Datos** | Se copian y pegan en cada documento | Se leen directamente del Excel |
| **Formato** | Se revisa en cada documento | Lo conserva la plantilla |
| **Nombres de archivo** | Cada persona los escribe a su manera | Siguen una misma regla: prefijo, mes y una columna |
| **Tiempo** | Crece con cada documento | Se prepara una vez y el lote sale en segundos |

Además, reduce los errores de copia: ningún dato se pega a mano, así que ningún documento recibe por error el valor de otra fila.

---

## Cómo funciona

La aplicación es un asistente de cinco pasos:

1. **Carga tus datos.** Eliges la hoja de cálculo. Cada fila será un documento.
2. **Carga tu plantilla.** Eliges el Word con las etiquetas entre llaves, como `{nombre}`.
3. **Conecta los campos.** Indicas qué columna llena cada etiqueta. Si una etiqueta y una columna tienen el mismo nombre, la aplicación las conecta sola.
4. **Nombra y genera.** Decides cómo se llamarán los archivos y generas los documentos.
5. **Descarga tus documentos.** Los guardas en Word o en PDF, uno a uno o todos en un ZIP.

El paso a paso detallado, con ejemplos y solución de problemas, está en el [manual de usuario](docs/manual-de-usuario.md).

---

## Documentos compatibles

### Archivos que recibe

| Archivo | Formatos aceptados |
|---|---|
| **Datos** | Excel (`.xlsx`, `.xlsm`, `.xlsb`, `.xls`), LibreOffice (`.ods`), Numbers (`.numbers`), `.csv` y `.tsv` |
| **Plantilla** | Word (`.docx`) |

Se lee la primera hoja del libro. La primera fila lleva los nombres de las columnas y cada una de las siguientes produce un documento. Cada archivo puede pesar hasta 25 MB.

### Archivos que entrega

- **Word (`.docx`)**, con el diseño y los estilos de la plantilla.
- **PDF**, convertido a partir del Word.

DocuMapper también reconoce los formatos numéricos del Excel, como moneda, porcentaje y separador de miles, y sugiere el mismo formato para el documento, de modo que los valores se vean como en la hoja.

### Documentos que encajan bien

DocuMapper funciona mejor con documentos de estructura fija en los que solo cambian algunos datos:

- **Informes periódicos:** de supervisión, de seguimiento o de gestión.
- **Certificados y constancias:** laborales, de asistencia o de capacitación.
- **Cartas y comunicados** con los datos de cada destinatario.
- **Cuentas de cobro y órdenes de compra.**
- **Actas y formatos internos.**
- **Contratos o anexos** con campos que cambian: nombre, identificación, valor o fechas.

### Lo que todavía no hace

- **Tablas de largo variable.** Cada fila del Excel produce un documento, así que no puede armar una tabla con un número distinto de filas en cada uno, como el detalle de compras de cada cliente.
- **Imágenes por documento.** No inserta una foto o una firma distinta en cada documento.
- **Etiquetas en el encabezado o el pie de página.** Solo se leen las que están en el cuerpo del documento.

---

## Arquitectura

### Visión general

DocuMapper sigue un modelo de **procesamiento en el cliente**: el trabajo pesado ocurre en el navegador del usuario y el servidor es deliberadamente liviano.

- **El navegador** lee la hoja de cálculo, lee la plantilla, llena un documento por cada fila y arma el ZIP. Los archivos no salen del equipo.
- **El servidor** entrega la página y solo tiene otra tarea: convertir a PDF cuando el usuario lo pide y lo confirma. Para eso envía cada documento a ConvertAPI, un servicio externo, sin su nombre real y sin guardar copias.

Esta decisión cumple dos objetivos. Primero, protege los datos personales que suelen llevar estos documentos. Segundo, mantiene bajo el costo del servidor, porque cada usuario procesa sus documentos con la capacidad de su propio equipo.

<!-- Diagrama provisional: reemplazar por el dibujo de la arquitectura -->

```mermaid
flowchart LR
    subgraph navegador["Equipo del usuario: navegador"]
        A["Hoja de cálculo"] --> C["Lectura de datos"]
        B["Plantilla Word"] --> D["Lectura de etiquetas"]
        C --> E["Conexión de campos"]
        D --> E
        E --> F["Generación: un .docx por fila"]
        F --> G["Descarga en Word o ZIP"]
    end
    subgraph servidor["Servidor: Node.js y Express"]
        H["POST /api/pdf"]
    end
    F -- "Solo si pide PDF y lo confirma" --> H
    H <--> I["ConvertAPI"]
    H -- "PDF" --> J["Descarga en PDF"]
```

### Frontend: organizado por funcionalidades

El frontend no usa un framework de JavaScript ni paso de compilación. Son archivos HTML y CSS, y módulos de JavaScript que Express entrega tal cual. Cada paso del asistente vive en su propia carpeta, con su JavaScript y su CSS:

```text
public/
├── core/        El asistente: estado único, pasos, navegación, barra guía y avance guardado
├── features/    Un módulo por paso o herramienta
│   ├── data/        Paso 1: lectura de la hoja de cálculo
│   ├── template/    Paso 2: lectura de etiquetas y vista previa de la plantilla
│   ├── mapping/     Paso 3: conexión de etiquetas y columnas
│   ├── naming/      Paso 4: nombres de archivo y generación
│   ├── download/    Paso 5: descargas y conversión a PDF
│   └── privacy/, help/, theme/   Aviso de privacidad, guía de uso y modo claro u oscuro
├── shared/      Utilidades y estilos que usan dos o más módulos
└── vendor/      Librerías y fuentes de terceros, servidas desde el propio dominio
```

Dos reglas mantienen el orden, y una prueba automática las verifica (`test/frontend/architecture.test.js`):

- Una funcionalidad solo importa de `core/` y `shared/`, nunca de otra funcionalidad. Cuando un paso afecta a otro, el cambio pasa por `core/workflow.js`.
- `shared/` no depende de `core/` ni de `features/`.

### Backend: organizado por capas

Cada petición recorre las capas en este orden:

```text
routes → middlewares → controllers → services → integrations
```

| Capa | Responsabilidad |
|---|---|
| `routes/` | Monta la API: `POST /api/pdf` y `GET /api/health` |
| `middlewares/` | Cabeceras de seguridad, identificador de cada petición, verificación del aviso de privacidad aceptado, carga de archivos en memoria, archivos estáticos y manejo de errores |
| `controllers/` | Solo HTTP: valida la petición y responde |
| `services/` | Convierte un documento en memoria, sin escribir en disco |
| `integrations/` | Único punto de contacto con ConvertAPI |

`config/config.js` es el único archivo que lee las variables de entorno, y `lib/logger.js` registra la actividad sin datos personales.

---

## Stack tecnológico

| Área | Tecnología | Para qué se usa |
|---|---|---|
| Lectura de hojas de cálculo | SheetJS (`xlsx`) | Lee Excel, LibreOffice, Numbers y CSV en el navegador |
| Generación de documentos | docxtemplater y PizZip | Llenan la plantilla de Word con los datos de cada fila |
| Vista previa | docx-preview | Muestra la plantilla en el navegador antes de generar |
| Interfaz | HTML, CSS, JavaScript (módulos ES), Bootstrap 5 y Bootstrap Icons | Construyen el asistente, sin paso de compilación |
| Animación | GSAP | Anima los íconos de la interfaz |
| Tipografía | Fontsource | Sirve las fuentes desde el propio dominio, sin Google Fonts |
| Servidor | Node.js, Express 4 y multer | Entrega la página y recibe el documento que se convierte a PDF |
| Conversión a PDF | ConvertAPI | Convierte Word a PDF; se le pide no guardar el archivo |
| Pruebas | `node --test` y ExcelJS | Prueban el backend y el frontend; ExcelJS crea libros de prueba |
| Integración continua | GitHub Actions | Ejecuta las pruebas en cada push y pull request hacia `main` |
| Gestor de paquetes | pnpm | Instala las versiones exactas que fija `pnpm-lock.yaml` |
| Despliegue | Render | Publica la aplicación en [documapper.onrender.com](https://documapper.onrender.com/) |

Todas las librerías de la página se sirven desde el propio dominio de DocuMapper, sin CDN, así que abrir la aplicación no envía la IP del usuario a otros proveedores.

---

## Preguntas frecuentes

### ¿Cuánto cuesta?

Nada. DocuMapper es gratis y no pide registro.

### ¿Será gratis siempre?

Hoy todas sus funciones son gratuitas. En el futuro es probable que se ofrezca una suscripción para procesos más avanzados.

### ¿Tengo que instalar algo?

No. DocuMapper funciona en el navegador, en computador o en celular.

### ¿Necesito saber programar?

No. Basta con escribir la plantilla en Word y organizar los datos en Excel. Las etiquetas son palabras entre llaves, como `{nombre}`.

### ¿Mis archivos se suben a un servidor?

Para generar los documentos de Word, no: todo ocurre en tu navegador y ningún servidor guarda tus archivos. La única excepción es el PDF. Para crearlo, cada documento se envía a ConvertAPI sin su nombre real, y solo después de que lo confirmas. Los detalles están en la [política de tratamiento de datos](https://documapper.onrender.com/privacidad.html).

### ¿Puedo retomar mi trabajo si cierro la página?

Sí, si lo autorizas en el aviso de privacidad. En ese caso, tu navegador guarda el avance hasta por 8 horas. Los documentos generados no se guardan, pero se vuelven a generar en segundos.

### ¿Cuántos documentos puedo generar?

No hay un límite fijo: depende de la memoria de tu equipo. Para lotes de más de 500 documentos, conviene dividirlos en partes.

---

<p align="center">
  <a href="https://documapper.onrender.com/">Probar DocuMapper</a>
  ·
  <a href="docs/manual-de-usuario.md">Manual de usuario</a>
  ·
  <a href="https://documapper.onrender.com/privacidad.html">Política de tratamiento de datos</a>
</p>
