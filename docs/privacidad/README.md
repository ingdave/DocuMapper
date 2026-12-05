# Privacidad y protección de datos: plan por fases

**Estado:** en curso
**Última actualización:** 5 de diciembre de 2026

## Objetivo

Que DocuMapper trate los archivos de los usuarios como información sensible, conforme a la Ley 1581 de 2012 y el Decreto 1377 de 2013:

- Los archivos se procesan en el equipo del usuario y no se guardan en ningún servidor.
- Solo salen del equipo si el usuario pide PDF y lo confirma.
- Ningún registro, dirección (URL) ni nombre enviado a un tercero contiene datos personales.
- Hay aviso de privacidad, autorización con casillas sin marcar por cada finalidad y una política pública.
- El avance se puede recuperar al recargar, si el usuario lo autoriza, y queda solo en su navegador.

## Decisiones

| Decisión | Estado |
|---|---|
| Leer la hoja de cálculo, leer la plantilla, generar los documentos y armar el ZIP en el navegador | **Aprobada** (4 dic. 2026) |
| **Papel de DocuMapper:** no recibe el contenido de los archivos, salvo en el PDF. La organización que carga el listado es la responsable ante sus titulares y declara que tiene su autorización. DocuMapper no puede garantizarlo; solo puede pedir esa declaración | **Aprobada** (4 dic. 2026). El abogado debe confirmarla |
| La política no promete «garantizamos»: describe las medidas y las excepciones | Propuesta |
| PDF con ConvertAPI sin retención, nombres neutros y confirmación antes de cada envío (opción a de la [evaluación](evaluacion.md#6-convertapi-lo-que-hace-hoy-y-cómo-mejorarlo)) | **Aprobada** (4 dic. 2026) |
| Duración del avance guardado: 8 horas | **Aprobada** (4 dic. 2026) |
| Tamaño máximo por archivo: 25 MB | **Aprobada** (4 dic. 2026) |
| Las URL de descarga no llevan nombres: `/api/download/<lote>/0001.docx`, y el nombre real va solo en `Content-Disposition` | **Aprobada** (4 dic. 2026) |
| Datos del responsable: nombre, identificación, domicilio, correo y teléfono | Pendiente del dueño. No se inventan |
| [Pendientes legales](pendientes.md) | En espera por decisión del dueño |

## Fases

| Fase | Qué resuelve | Esfuerzo | Depende de | Estado |
|---|---|---|---|---|
| [0. SheetJS](fase-0-sheetjs.md) | Que el servidor arranque y las pruebas corran | Minutos | — | Hecha |
| [1. Contención en producción](fase-1-contencion.md) | Riesgos del sitio publicado mientras se migra | Medio día | 0 | Hecha. Lo temporal se retiró en la fase 2 |
| [2. Procesamiento en el navegador](fase-2-navegador.md) | Los archivos no salen del equipo | 1 a 2 días | 0 | Hecha, en revisión |
| [3. PDF sin retención](fase-3-pdf.md) | ConvertAPI sin almacenamiento ni nombres reales | Medio día | 2 | Hecha, en revisión |
| [4. Cabeceras y menos terceros](fase-4-cabeceras.md) | La página no envía datos a otros dominios | Medio día | 2 | Hecha, en revisión |
| [5. Autorización y aviso](fase-5-autorizacion.md) | Casillas y aviso de privacidad | Medio día | 2 y 3 | Hecha, en revisión. Faltan los datos del responsable |
| [6. Página de política](fase-6-politica.md) | Política pública de tratamiento de datos | Medio día | 3, 4, 5 y los datos del responsable | Hecha, en revisión. Faltan los datos del responsable |
| [7. Avance guardado](fase-7-avance.md) | Recuperar el trabajo al recargar | Medio día | 5 | Hecha, en revisión |
| [8. Revisión legal](fase-8-revision-legal.md) | Validación del abogado y publicación | Según el abogado | 6 y los [pendientes](pendientes.md) | Por hacer |

## Reglas para todas las fases

- Cada fase se entrega por separado, con pruebas, y se revisa antes de seguir.
- La política solo describe medidas que ya existen en el código publicado.
- Ningún registro, URL o nombre de archivo enviado a un tercero contiene datos personales.
- Al cerrar una fase se marcan sus tareas en su documento y se actualiza su estado en esta tabla.

## Otros documentos

- [Evaluación](evaluacion.md): por qué se eligió este camino, el diagnóstico del código y las fuentes consultadas.
- [Pendientes legales](pendientes.md): lo que exige la ley y quedó en espera.

> Los textos legales de esta carpeta son borradores técnicos, no asesoría jurídica. Antes de publicarlos debe revisarlos un abogado.
