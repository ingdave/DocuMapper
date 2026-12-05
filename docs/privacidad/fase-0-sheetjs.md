# Fase 0. Instalar SheetJS

[← Volver al plan](README.md)

**Estado:** hecha (4 dic. 2026) · **Esfuerzo:** minutos · **Depende de:** nada

## Objetivo

Que el servidor arranque y las pruebas corran. El lector de hojas de cálculo ya usa SheetJS. En la fase 2 también se usará en el navegador.

## Por qué la instala el dueño

La versión de SheetJS en npm (0.18.5) tiene fallas de seguridad conocidas. La versión mantenida (0.20.3) se distribuye desde el servidor oficial del proyecto, y el modo de permisos automático bloqueó instalarla desde ahí.

## Tareas

- [x] 0.1 El dueño ejecuta `pnpm add https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`.
- [x] 0.2 Correr `pnpm test`: deben pasar las pruebas de `.xlsx`, `.xls`, `.ods`, `.xlsb`, CSV, TSV, archivos rechazados y archivos dañados.
- [x] 0.3 Comparar el lector nuevo con el anterior (ExcelJS) sobre los mismos `.xlsx`: fechas, montos, porcentajes y filas vacías deben salir iguales.
- [x] 0.4 Decidir si `exceljs` pasa a `devDependencies`, porque solo lo usan las pruebas.

## Terminado cuando

- El servidor arranca con `pnpm start`.
- `pnpm test` pasa completo.
- La comparación del paso 0.3 no muestra diferencias, o las diferencias están explicadas y aceptadas.

## Resultado

- El dueño instaló SheetJS 0.20.3. `pnpm test` pasa completo (22 pruebas).
- Comparación 0.3: el ejemplo (8 filas) y el listado real (127 filas × 31 columnas) salen iguales con ExcelJS y con SheetJS: mismos encabezados, mismos formatos detectados (moneda y porcentaje) y ninguna celda distinta.
- `exceljs` pasó a `devDependencies`: solo lo usan las pruebas.
