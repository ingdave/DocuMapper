// Hojas de cálculo que se pueden cargar. Va en un archivo aparte y sin dependencias:
// data.js lo usa para revisar el archivo al elegirlo, y read-sheet.js para leerlo.
// read-sheet.js se descarga solo al leer, porque SheetJS pesa cerca de 1 MB.
export const SHEET_EXTENSIONS = ['.xlsx', '.xlsm', '.xlsb', '.xls', '.ods', '.numbers', '.csv', '.tsv'];

export const isSheetFile = name => SHEET_EXTENSIONS.some(extension => name.toLowerCase().endsWith(extension));
