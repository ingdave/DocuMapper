import * as XLSX from 'xlsx';
import fs from 'fs';
import path from 'path';
import { registrar, registrarError } from '../registro.js';

// Hojas de cálculo que se pueden cargar. Si cambias esta lista, cambia también SHEET_EXTENSIONS en public/app.js
export const SHEET_EXTENSIONS = ['.xlsx', '.xlsm', '.xlsb', '.xls', '.ods', '.numbers', '.csv', '.tsv'];
const TEXT_EXTENSIONS = ['.csv', '.tsv'];
// Estos formatos son archivos ZIP. Si no empiezan como ZIP, están dañados o protegidos con contraseña.
// El .xls no se revisa: muchos sistemas exportan como .xls páginas HTML o texto, y SheetJS los lee.
const ZIP_EXTENSIONS = ['.xlsx', '.xlsm', '.xlsb', '.ods', '.numbers'];
const ZIP_SIGNATURE = 0x04034b50; // «PK\x03\x04»

// Cuántas filas de datos se revisan para detectar el formato de cada columna
const FORMAT_SCAN_ROWS = 5;

const isBlank = value => value === null || value === undefined || value === '';
const pad = number => String(number).padStart(2, '0');

// Fecha como dd/mm/aa, sin zona horaria: se toma del número de serie de la hoja
function formatDate({ y, m, d }) {
  return `${pad(d)}/${pad(m)}/${String(y).slice(-2)}`;
}

// Detectar tipo de formato desde el formato de número de la celda
function detectFormatType(numFmt) {
  if (!numFmt || numFmt === 'General') return null;
  const fmt = String(numFmt);
  // Porcentaje: contiene %
  if (/%/.test(fmt)) {
    return 'percentage';
  }
  // Moneda: símbolos $, €, £, ¥ o formatos contables con _-$
  if (/[$€£¥]/.test(fmt) || /_-.*\$/.test(fmt) || /"COP"|"USD"|"EUR"/.test(fmt)) {
    return 'currency';
  }
  // Formato contable (empieza con _- y tiene #)
  if (/^_/.test(fmt) && /#/.test(fmt)) {
    return 'currency';
  }
  // Separador de miles sin símbolo de moneda: #,##0
  if (/#,##0/.test(fmt)) {
    return 'thousands';
  }
  return null;
}

// ===== Excel, OpenDocument y Numbers =====
// Cada celda queda como { value, numFmt }. Los números se conservan como número para poder darles formato después.
function readCell(cell, date1904) {
  if (!cell || isBlank(cell.v)) return { value: '' };

  if (cell.t === 'n') {
    // Las fechas son números con formato de fecha
    if (cell.z && XLSX.SSF.is_date(cell.z)) {
      return { value: formatDate(XLSX.SSF.parse_date_code(cell.v, { date1904 })) };
    }
    return { value: cell.v, numFmt: cell.z };
  }
  // Errores de fórmula (#N/A, #DIV/0!...): se muestran como en la hoja
  if (cell.t === 'e') return { value: cell.w || '' };
  return { value: String(cell.v) };
}

function readWorkbookRows(buffer, extension) {
  if (ZIP_EXTENSIONS.includes(extension) && (buffer.length < 4 || buffer.readUInt32LE(0) !== ZIP_SIGNATURE)) {
    throw new Error(`El archivo ${extension} no tiene el formato esperado`);
  }
  const workbook = XLSX.read(buffer, { type: 'buffer', cellNF: true });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet || !sheet['!ref']) return [];

  const date1904 = Boolean(workbook.Workbook?.WBProps?.date1904);
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const rows = [];
  // Siempre desde la fila 1 y la columna A, aunque estén vacías: la fila 1 son los encabezados
  for (let r = 0; r <= range.e.r; r++) {
    const row = [];
    for (let c = 0; c <= range.e.c; c++) {
      row.push(readCell(sheet[XLSX.utils.encode_cell({ r, c })], date1904));
    }
    rows.push(row);
  }
  return rows;
}

// ===== CSV y TSV =====
// Se leen sin SheetJS: su detector confunde un CSV que empieza con «ID;» con otro formato
// y lee fechas como 01/02/2024 al estilo de EE. UU.

// Excel en Windows guarda CSV en UTF-8 o en ANSI (Windows-1252), según la versión
function decodeText(buffer) {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buffer);
  } catch {
    return new TextDecoder('windows-1252').decode(buffer);
  }
}

// El separador más frecuente en la primera línea, sin contar lo que va entre comillas
function guessSeparator(line) {
  const counts = { ',': 0, ';': 0, '\t': 0, '|': 0 };
  let inQuotes = false;
  for (const char of line) {
    if (char === '"') inQuotes = !inQuotes;
    else if (!inQuotes && char in counts) counts[char]++;
  }
  const [best, count] = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
  return count > 0 ? best : ',';
}

function parseDelimited(text, forcedSeparator) {
  let start = 0;
  let separator = forcedSeparator;
  // Excel puede escribir «sep=;» en la primera línea para indicar el separador
  const sepLine = /^sep=(.)\r?\n/i.exec(text);
  if (sepLine) {
    separator = sepLine[1];
    start = sepLine[0].length;
  }
  if (!separator) {
    const lineEnd = text.search(/\r?\n/);
    separator = guessSeparator(text.slice(start, lineEnd === -1 ? undefined : lineEnd));
  }

  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  for (let i = start; i < text.length; i++) {
    const char = text[i];
    if (inQuotes) {
      if (char !== '"') field += char;
      else if (text[i + 1] === '"') {
        field += '"';
        i++;
      } else inQuotes = false;
    } else if (char === '"' && field === '') {
      inQuotes = true;
    } else if (char === separator) {
      row.push(field);
      field = '';
    } else if (char === '\n' || char === '\r') {
      if (char === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += char;
    }
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return { rows, separator };
}

// Solo se convierten en número los valores sin ambigüedad. Con «;» como separador
// (configuración regional en español) la coma es el decimal. Lo demás queda como texto.
function toNumberIfPlain(text, decimalComma) {
  const value = text.trim();
  if (/^-?(0|[1-9]\d*)$/.test(value)) return Number(value);
  if (decimalComma && /^-?(0|[1-9]\d*),\d+$/.test(value)) return Number(value.replace(',', '.'));
  if (!decimalComma && /^-?(0|[1-9]\d*)\.\d+$/.test(value)) return Number(value);
  return text;
}

function readDelimitedRows(buffer, extension) {
  const { rows, separator } = parseDelimited(decodeText(buffer), extension === '.tsv' ? '\t' : null);
  const decimalComma = separator === ';';
  return rows.map(row => row.map(text => ({ value: toNumberIfPlain(text, decimalComma) })));
}

// ===== Resultado común para todos los formatos =====
function buildResult(rows) {
  // Encabezados con su número de columna real: se saltan las celdas vacías
  const headerMap = [];
  (rows[0] || []).forEach((cell, col) => {
    if (!isBlank(cell.value)) headerMap.push({ name: String(cell.value), col });
  });
  const headers = headerMap.map(h => h.name);

  // Detectar formatos de columna desde las primeras filas de datos
  const columnFormats = {};
  rows.slice(1, 1 + FORMAT_SCAN_ROWS).forEach(row => {
    headerMap.forEach(({ name, col }) => {
      const cell = row[col];
      if (columnFormats[name] || !cell || isBlank(cell.value)) return;
      const detectedFormat = detectFormatType(cell.numFmt);
      if (detectedFormat) columnFormats[name] = detectedFormat;
    });
  });

  // Una fila por documento; las filas sin ningún dato se omiten
  const data = [];
  rows.slice(1).forEach(row => {
    const rowData = {};
    headerMap.forEach(({ name, col }) => {
      rowData[name] = row[col] ? row[col].value : '';
    });
    if (Object.values(rowData).some(value => value !== '')) data.push(rowData);
  });

  return { headers, data, columnFormats };
}

export const excelController = {
  parseExcel: async (req, res) => {
    if (!req.file) {
      return res.status(400).json({ error: 'No se cargó ningún archivo' });
    }

    try {
      const extension = path.extname(req.file.originalname).toLowerCase();
      if (!SHEET_EXTENSIONS.includes(extension)) {
        return res.status(400).json({ error: 'Formato no admitido. Usa una hoja de cálculo: .xlsx, .xls, .ods o .csv.' });
      }

      const buffer = await fs.promises.readFile(req.file.path);
      let rows;
      try {
        rows = TEXT_EXTENSIONS.includes(extension)
          ? readDelimitedRows(buffer, extension)
          : readWorkbookRows(buffer, extension);
      } catch (readError) {
        registrarError(req, 'hoja_ilegible', readError);
        return res.status(400).json({ error: 'No pudimos leer este archivo. Revisa que sea una hoja de cálculo válida y que no tenga contraseña.' });
      }

      const { headers, data, columnFormats } = buildResult(rows);
      registrar(req, 'hoja', { formato: extension, columnas: headers.length, filas: data.length });
      res.json({
        success: true,
        headers,
        data,
        columnFormats,
        totalRows: data.length,
        filename: req.file.originalname
      });
    } catch (error) {
      registrarError(req, 'hoja_error', error);
      res.status(500).json({ error: 'No pudimos leer este archivo. Inténtalo de nuevo.' });
    } finally {
      // La hoja de cálculo se borra apenas se lee
      await fs.promises.rm(req.file.path, { force: true }).catch(() => {});
    }
  }
};
