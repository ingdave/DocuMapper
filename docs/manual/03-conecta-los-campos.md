[← Paso 2. Carga tu plantilla](02-carga-tu-plantilla.md) · [Índice](../manual-de-usuario.md) · [Paso 4. Nombra y genera →](04-nombra-y-genera.md)

# Paso 3. Conecta los campos

En el panel de pasos se llama **Conexión**. Aquí indicas qué columna del Excel llena cada etiqueta de la plantilla. Cuando una etiqueta y una columna quedan conectadas, una línea las une.

![Animación: las etiquetas sugeridas ya están conectadas; con Ir al campo pendiente se elige la columna Valor para {Valor_Total}, se le da formato de moneda, se revisan otros documentos con las flechas y se hace clic en Siguiente](../../public/assets/guia/paso-3-conectar-campos.gif)

## Cómo se ve este paso

- **A la izquierda**, la lista de conexiones. Arriba dice cuántos campos van conectados, por ejemplo *5 de 6 campos conectados*, con una barra que se llena. Cuando están todos, aparece un visto.
- Cada fila tiene la **etiqueta de Word** (en azul) y, a su lado, la **columna de Excel** que la llena (en verde).
- **A la derecha**, la **vista previa**: tu plantilla con los datos de un documento.

## Cómo hacerlo

1. **Revisa las sugerencias.** Si una etiqueta y una columna tienen el mismo nombre, DocuMapper ya las conectó y debajo dice *Sugerida por su nombre*. Para comparar los nombres no importan las tildes, las mayúsculas, los espacios ni los guiones bajos.
2. **Conecta las que faltan.** Haz clic en **Ir al campo pendiente**: la lista baja hasta la primera etiqueta sin conectar. Abre su lista de columnas y elige la que le corresponde.
3. **Elige el formato de los números.** Si la columna tiene números, debajo aparece la opción **Formato**. Elige cómo se escribirán en el documento (ver la tabla de abajo).
4. **Revisa la vista previa.** Usa las flechas para ver los datos de otros documentos.
5. Cuando todos los campos estén conectados, haz clic en **Siguiente**.

## Los formatos de número

La opción **Formato** solo aparece en las columnas con números. Si en Excel la columna ya tiene formato de moneda, de porcentaje o de miles, DocuMapper lo detecta y lo deja elegido.

| Formato | El valor `1500.5` se escribe así | Úsalo para |
|---|---|---|
| **Como está en Excel** | `1500.5` | Códigos, cédulas, años o números de documento |
| **Moneda ($ 1.500)** | `$ 1.500,50` | Valores, precios y pagos |
| **Miles (1.500)** | `1.500,50` | Cantidades grandes sin signo de pesos |
| **Porcentaje (25,00%)** | `0.25` se escribe `25,00%` | Tasas, descuentos y comisiones |

Los formatos usan punto para los miles y coma para los decimales, como en Colombia. Los números enteros se escriben sin decimales: `850000` en moneda queda `$ 850.000`.

## La vista previa

Muestra tu plantilla con los datos de un documento a la vez y se actualiza con cada cambio. Arriba dice cuál estás viendo, por ejemplo *Documento 1 de 8*.

| Lo que ves en la vista previa | Qué significa |
|---|---|
| El dato resaltado en color | La etiqueta está conectada y así quedará en ese documento |
| *en blanco*, en gris y cursiva | La celda de esa fila está vacía: el espacio quedará en blanco |
| La etiqueta con sus llaves, como `{Valor_Total}` | Todavía no está conectada |

Si la plantilla no se pudo dibujar en el paso 2, la vista previa muestra una lista con cada etiqueta y su dato. Ahí verás *Sin conectar* o *Quedará en blanco*.

## Botones y opciones de este paso

| Botón u opción | Dónde está | Para qué sirve |
|---|---|---|
| Lista de columnas (**Elige una columna**) | A la derecha de cada etiqueta | Elige qué columna llena esa etiqueta. Si eliges **Elige una columna**, la etiqueta queda desconectada. |
| **Formato** | Debajo de la columna, solo si tiene números | Elige cómo se escribe el número: como está en Excel, moneda, miles o porcentaje |
| Flecha **‹** | Vista previa, arriba a la derecha | Muestra el documento anterior. Se apaga en el primero. |
| Flecha **›** | Vista previa, arriba a la derecha | Muestra el documento siguiente. Se apaga en el último. |
| **Ir al campo pendiente** (azul) | Barra guía | Baja hasta la siguiente etiqueta sin conectar y deja seleccionada su lista de columnas. Aparece mientras falten conexiones. |
| **Siguiente** (verde) | Barra guía | Te lleva al paso 4. Aparece cuando todas las etiquetas están conectadas. |
| **Atrás** | Barra guía | Vuelve al paso 2 |
| **Empezar de nuevo** | Barra guía | Borra todo y vuelve a empezar |

## Mensajes que puedes ver

| Mensaje | Dónde aparece | Qué significa |
|---|---|---|
| Sugerida por su nombre. | Debajo de la columna | DocuMapper conectó esta etiqueta porque tiene el mismo nombre que la columna. Revisa que sea la correcta. |
| 2 documentos tendrán este espacio en blanco. | Debajo de la columna, en amarillo | Esa columna tiene celdas vacías. Puedes continuar: ese espacio quedará vacío en esos documentos. |
| Primero conecta 1 campo pendiente. | Arriba a la derecha, al hacer clic en el paso 4 del panel | Falta conectar etiquetas. Usa **Ir al campo pendiente**. |

## Consejos

- **Debes conectar todas las etiquetas para continuar.** Las celdas vacías sí están permitidas.
- **Revisa dos o tres documentos con las flechas**, sobre todo el primero y el último, antes de seguir.
- **Si cambias una conexión después de generar**, tendrás que volver a generar en el paso 4. El panel te lo recuerda con *Genera otra vez*.
- **¿Una columna con números que son códigos?** Déjala en **Como está en Excel** para que no aparezcan puntos ni signos.

---

[← Paso 2. Carga tu plantilla](02-carga-tu-plantilla.md) · [Índice](../manual-de-usuario.md) · [Paso 4. Nombra y genera →](04-nombra-y-genera.md)
