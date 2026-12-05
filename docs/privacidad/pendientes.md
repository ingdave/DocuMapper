# Pendientes legales

[← Volver al plan](README.md)

**Estado:** en espera por decisión del dueño (4 dic. 2026). Se retoman en la [fase 8](fase-8-revision-legal.md), con el abogado.

Son obligaciones de la Ley 1581 de 2012 y sus decretos que el plan todavía no resuelve. No impiden avanzar con las fases técnicas, pero sí publicar la política como definitiva.

| # | Pendiente | Por qué importa | Fase relacionada |
|---|---|---|---|
| 1 | **Guardar prueba de la autorización** | La ley exige conservar copia de la autorización. Si todo ocurre en el navegador, el servidor no se entera de cada aceptación, así que hay que decidir si se envía un registro anónimo (fecha, versión e identificador aleatorio) a una base de datos o servicio de registros | 5 |
| 2 | **Procedimiento real de consultas y reclamos** | No basta con publicar un correo: alguien tiene que recibir, registrar y responder dentro de los plazos (10 días hábiles para consultas y 15 para reclamos) | 6 |
| 3 | **Manual interno de políticas y procedimientos** | La ley lo exige a los responsables del tratamiento | 8 |
| 4 | **Qué hacer ante un incidente de seguridad**, incluido avisar a la SIC | La ley obliga a informar las violaciones a los códigos de seguridad | 8 |
| 5 | **Datos sensibles y de menores** | Los listados podrían traer datos de salud o de menores de edad. Hoy el plan solo recomienda no cargarlos; la ley pide un tratamiento especial | 5 y 6 |
| 6 | **Envío de datos fuera de Colombia** | Render (alojamiento) y ConvertAPI (PDF) están fuera del país. Hay que definir si basta con aceptar sus DPA como acuerdo de transmisión. Además, ConvertAPI afirma en su página que con `StoreFile=false` convierte en memoria sin guardar nada, pero no lo publica como política formal ni dice cuánto conserva el archivo recibido: conviene pedírselo por escrito | 3 y 6 |

## Para confirmar con el abogado

- **El papel de DocuMapper**, ya aprobado por el dueño: si los documentos se generan en el navegador, DocuMapper no recibe el contenido de los archivos y quizá no sea responsable ni encargado de esos datos, salvo en el PDF. La organización que carga el listado responde ante sus titulares.
- **Si aplica el Registro Nacional de Bases de Datos.** Probablemente no, porque DocuMapper no conserva una base de datos.
- **Cómo atender a un titular** cuyos datos cargó otra persona.
