[← Índice del manual](../manual-de-usuario.md) · [Paso 1. Carga tus datos →](01-carga-tus-datos.md)

# Conoce la pantalla

Antes de empezar, conviene saber dónde está cada cosa. La pantalla de DocuMapper tiene cuatro zonas, y algunas de ellas se ven en todos los pasos.

![Pantalla de DocuMapper con sus cuatro zonas numeradas](../../public/assets/guia/pantalla-zonas.png)

| Zona | Qué es | Qué encuentras |
|---|---|---|
| **1. Panel de pasos** | La columna de la izquierda | Los cinco pasos y en qué vas en cada uno |
| **2. Área de trabajo** | El centro de la pantalla | El título del paso, una indicación corta y lo que debes hacer en ese paso |
| **3. Barra guía** | La franja de abajo | Lo que falta hacer, el botón que lo hace, **Atrás** y **Empezar de nuevo** |
| **4. Herramientas** | Abajo, en la columna de la izquierda | **Modo oscuro**, **Guía de uso** y **Política de privacidad** |

Esta animación recorre el panel de pasos, la Guía de uso, el modo oscuro y la política de privacidad:

![Animación: el cursor recorre el panel de pasos, abre la Guía de uso, va al glosario con su índice, cambia al modo oscuro y de vuelta, y abre la política de privacidad dentro de la aplicación](../../public/assets/guia/interfaz-general.gif)

---

## 1. El panel de pasos

Muestra los cinco pasos en orden. Debajo del nombre de cada paso aparece un resumen corto de tu avance.

### Qué significa cada círculo

| Cómo se ve | Qué significa |
|---|---|
| Círculo azul con el número | Es el paso en el que estás |
| Círculo verde con un visto (✓) | El paso está completo |
| Círculo con borde continuo | Puedes abrir ese paso |
| Círculo con borde punteado | El paso está bloqueado: falta algo en un paso anterior |

### El resumen debajo de cada paso

| Paso | Antes de completarlo | Después de completarlo |
|---|---|---|
| **Datos** | Falta el Excel | Cuántas filas tiene, por ejemplo *8 filas* |
| **Plantilla** | Falta la plantilla | Cuántas etiquetas tiene, por ejemplo *6 etiquetas* |
| **Conexión** | Une Excel y Word | Cuántos campos van conectados, por ejemplo *5 de 6 conectados* |
| **Nombres** | Nombra los archivos | Nombres definidos |
| **Descarga** | Word o PDF | Cuántos documentos están listos, por ejemplo *8 listos* |

Si cambias algo después de generar, el paso **Descarga** dice *Genera otra vez*.

### Para qué sirve hacer clic en un paso

- **En un paso abierto:** te lleva a ese paso. Puedes ir y volver sin perder lo que hiciste.
- **En un paso bloqueado:** no te lleva, pero te dice qué falta en un aviso arriba a la derecha:

| Aviso | Qué falta |
|---|---|
| Primero carga tu Excel. | Cargar la hoja de cálculo en el paso 1 |
| Primero carga tu plantilla Word. | Cargar la plantilla en el paso 2 |
| Primero conecta 1 campo pendiente. | Conectar las etiquetas que faltan en el paso 3 |
| Primero genera los documentos. | Hacer clic en **Generar** en el paso 4 |
| Hiciste cambios, así que vuelve a generar los documentos. | Volver a generar en el paso 4, porque cambiaste algo |
| Espera a que termine la tarea actual. | Esperar: la aplicación está leyendo, generando o convirtiendo |

## 2. El área de trabajo

Arriba están el **título del paso** y una **indicación** corta con lo que debes hacer. Debajo está el contenido del paso: la zona de carga, la tabla de tus datos, la vista previa de la plantilla, las conexiones, los nombres o la lista de documentos. Cada página de este manual explica el área de trabajo de su paso.

En los pasos 1 y 2 puedes **soltar el archivo en cualquier parte de la ventana**, no solo en la zona de carga.

## 3. La barra guía

Aparece al cargar el Excel. A la izquierda dice qué hacer ahora; a la derecha están los botones.

### El botón principal

Siempre está a la derecha y siempre hace la siguiente acción. Su texto cambia según el paso: **Siguiente**, **Ir al campo pendiente**, **Generar**, **ZIP en Word** o **ZIP en PDF**. Su color indica si puedes seguir:

| Color | Qué significa |
|---|---|
| **Verde** | Todo está bien para seguir |
| **Azul** | Hay una acción por hacer, por ejemplo conectar un campo pendiente |
| **Gris** | Está apagado: primero completa lo que pide el mensaje |

### Los mensajes

| Mensaje | Cuándo aparece |
|---|---|
| Un reloj que gira y una barra que se llena | Mientras la aplicación lee un archivo, genera o convierte. Dice *No cierres esta ventana*. Si tarda más de 8 segundos, dice que sigue en proceso. |
| **Hay un problema por resolver** | Algo salió mal. Debajo explica qué pasó y qué hacer. Ver [Problemas y preguntas frecuentes](problemas-y-preguntas.md). |
| Mensajes en verde, como **Todo listo para generar** | Puedes seguir |
| Mensajes en amarillo, como **Hay nombres de archivo repetidos** o **No se llenará: {…}** | Puedes seguir, pero conviene revisar algo |
| Mensajes en rojo, como **Rellena los campos obligatorios** | Falta un dato obligatorio |

### Botones de la barra guía

| Botón | Cuándo aparece | Para qué sirve |
|---|---|---|
| **Empezar de nuevo** | Cuando ya cargaste algún archivo | Borra lo que hiciste y vuelve al paso 1. Antes te pide confirmación. |
| **Atrás** | Desde el paso 2 | Vuelve al paso anterior sin perder lo que hiciste |
| **Botón principal** | En todos los pasos con algo cargado | Hace la siguiente acción, como se explica arriba |

Mientras hay una tarea en curso, **Atrás** y **Empezar de nuevo** se apagan.

![Animación: Atrás regresa al paso 2, el panel lleva a otros pasos y Empezar de nuevo borra todo después de confirmar](../../public/assets/guia/navegar-y-empezar-de-nuevo.gif)

### La ventana «¿Empezar de nuevo?»

Se abre al hacer clic en **Empezar de nuevo**. Avisa que se borrarán el Excel y la plantilla que cargaste, las conexiones y los documentos generados. Tus archivos guardados en el equipo no se tocan.

| Botón | Para qué sirve |
|---|---|
| **Seguir aquí** | Cierra la ventana sin borrar nada |
| **Aceptar** | Borra todo, también el avance guardado, y vuelve al paso 1 |

## 4. Las herramientas

| Botón | Para qué sirve |
|---|---|
| **Modo oscuro** / **Modo claro** | Cambia los colores de la aplicación. El navegador recuerda tu elección para la próxima vez. |
| **Guía de uso** | Abre este mismo manual en una ventana grande, en la sección del paso en que estás. Con su índice vas a cualquier otra sección, y con **Anterior** y **Siguiente**, al final de cada una, lo recorres en orden. Trae las animaciones, el glosario, los problemas frecuentes y los archivos de ejemplo. Se cierra con la **X** o con la tecla **Esc**. |
| **Política de privacidad** | Abre la política de tratamiento de datos en una ventana dentro de la aplicación, sin que pierdas tu trabajo. Se cierra con la **X** o con la tecla **Esc**. |
| **LinkedIn** | Lleva al perfil del desarrollador de DocuMapper, en otra pestaña |

---

## El aviso de privacidad

La primera vez que intentas cargar un archivo, DocuMapper abre el **aviso de privacidad**. Explica qué pasa con tus archivos y te pide aceptarlo. Sin aceptarlo, la aplicación no lee ningún archivo.

Tu aceptación se guarda solo en tu navegador. Si el aviso cambia, la aplicación te lo vuelve a mostrar.

La animación del [paso 1](01-carga-tus-datos.md) muestra el aviso completo.

### Botones y casillas del aviso

| Botón o casilla | Para qué sirve |
|---|---|
| Casilla **Acepto la política de tratamiento de datos…** | Es obligatoria. Al marcarla, declaras que aceptas la política y que tu organización tiene autorización de las personas cuyos datos están en tus archivos. |
| Casilla **Guardar mi avance en este navegador, hasta por 8 horas** | Es opcional. Ver [Tu avance guardado](#tu-avance-guardado). |
| **Aceptar y continuar** | Se activa al marcar la casilla obligatoria. Guarda tu aceptación y sigue con lo que ibas a hacer, por ejemplo elegir el archivo. |
| **Cancelar** o **X** | Cierra el aviso sin aceptarlo. No se carga ningún archivo. |
| Enlace **política de tratamiento de datos** | Abre la política completa en una ventana dentro de la aplicación |

### Si ya lo aceptaste

El aviso no vuelve a abrirse mientras no cambie. Para retirar tu aceptación o borrar tu avance guardado se usa la política:

1. Haz clic en **Política de privacidad**, en la columna de la izquierda (en el celular, su ícono arriba a la derecha).
2. En su índice, entra a la sección 14, **Borrar los datos**.
3. Haz clic en el botón rojo **Borrar**.

Se borran tu aceptación, tu avance guardado y tus preferencias, como el modo oscuro. La próxima vez que cargues un archivo se abrirá el aviso otra vez.

## Tu avance guardado

Si marcaste **Guardar mi avance** en el aviso, tu navegador recuerda la hoja de cálculo, la plantilla, las conexiones y los nombres. Si recargas o cierras la página, al volver retomas donde ibas y aparece el aviso *Recuperamos tu avance de las…*.

- Se borra a las **8 horas** del último cambio, con **Empezar de nuevo** o al [borrar los datos de este navegador](#si-ya-lo-aceptaste).
- Los documentos generados **no** se guardan. Al volver, haz clic en **Generar** en el paso 4: se crean de nuevo en segundos.
- Se guarda solo en ese navegador y en ese equipo.

## En el celular

DocuMapper funciona igual en el celular, con estos cambios:

- El **panel de pasos** está arriba, con los cinco pasos en una fila.
- **Modo oscuro**, **Guía de uso** y **Política de privacidad** aparecen como íconos arriba a la derecha.
- La zona de carga dice **Toca para elegir** en lugar de **Arrastra aquí**.
- Los créditos y el enlace a la política están al final de cada paso.

---

[← Índice del manual](../manual-de-usuario.md) · [Paso 1. Carga tus datos →](01-carga-tus-datos.md)
