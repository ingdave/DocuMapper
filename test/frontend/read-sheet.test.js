import { test } from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import { leerHoja, SHEET_EXTENSIONS } from '../../public/features/data/read-sheet.js';

const leer = (contenido, nombre) =>
  leerHoja(nombre, typeof contenido === 'string' ? new TextEncoder().encode(contenido) : new Uint8Array(contenido));

// Libro con una fecha y un valor en pesos, escrito con SheetJS en el formato pedido
function crearLibro(bookType) {
  const hoja = XLSX.utils.aoa_to_sheet([['Nombre', 'Fecha', 'Valor'], ['Ana', 45366, 850000]]);
  hoja.B2.z = 'dd/mm/yyyy'; // 45366 = 15 de marzo de 2024
  hoja.C2.z = '"$"#,##0';
  const libro = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(libro, hoja, 'Datos');
  return XLSX.write(libro, { bookType, type: 'buffer' });
}

test('acepta los 8 formatos de siempre', () => {
  assert.deepEqual(SHEET_EXTENSIONS, ['.xlsx', '.xlsm', '.xlsb', '.xls', '.ods', '.numbers', '.csv', '.tsv']);
});

test('lee un .xlsx con filas vacías', async () => {
  const libro = new ExcelJS.Workbook();
  libro.addWorksheet('Datos').addRows([['Nombre'], ['Ana'], [], ['Luis']]);
  const hoja = leer(await libro.xlsx.writeBuffer(), 'datos.xlsx');
  assert.deepEqual(hoja.data, [{ Nombre: 'Ana' }, { Nombre: 'Luis' }]);
});

test('lee fechas y detecta moneda en un .xlsx', async () => {
  const libro = new ExcelJS.Workbook();
  const hoja = libro.addWorksheet('Datos');
  hoja.addRows([['Nombre', 'Fecha', 'Valor'], ['Ana', new Date(Date.UTC(2024, 2, 15)), 850000]]);
  hoja.getCell('B2').numFmt = 'dd/mm/yyyy';
  hoja.getCell('C2').numFmt = '"$"#,##0';
  const excel = leer(await libro.xlsx.writeBuffer(), 'datos.xlsx');
  assert.deepEqual(excel.data, [{ Nombre: 'Ana', Fecha: '15/03/24', Valor: 850000 }]);
  assert.deepEqual(excel.columnFormats, { Valor: 'currency' });
});

for (const [extension, bookType] of [['.xls', 'biff8'], ['.ods', 'ods'], ['.xlsb', 'xlsb']]) {
  test(`lee un archivo ${extension}`, () => {
    const excel = leer(crearLibro(bookType), `datos${extension}`);
    assert.deepEqual(excel.headers, ['Nombre', 'Fecha', 'Valor']);
    assert.deepEqual(excel.data, [{ Nombre: 'Ana', Fecha: '15/03/24', Valor: 850000 }]);
  });
}

test('lee un CSV con punto y coma, comillas y tildes', () => {
  // Empieza con «ID;», que otros lectores confunden con el formato SYLK
  const csv = '﻿ID;Nombre;Valor;Nota\r\n1;"Pérez, Ana";1234,5;"dice ""hola"""\r\n\r\n2;Luis;850000;\r\n';
  const excel = leer(csv, 'datos.csv');
  assert.deepEqual(excel.headers, ['ID', 'Nombre', 'Valor', 'Nota']);
  assert.deepEqual(excel.data, [
    { ID: 1, Nombre: 'Pérez, Ana', Valor: 1234.5, Nota: 'dice "hola"' },
    { ID: 2, Nombre: 'Luis', Valor: 850000, Nota: '' }
  ]);
});

test('lee un CSV guardado en ANSI y conserva los ceros a la izquierda', () => {
  const csv = Buffer.from('Ciudad,Código\nBogotá,0012\n', 'latin1');
  assert.deepEqual(leer(csv, 'datos.csv').data, [{ Ciudad: 'Bogotá', Código: '0012' }]);
});

test('lee un TSV', () => {
  assert.deepEqual(leer('Nombre\tValor\nAna\t1.5\n', 'datos.tsv').data, [{ Nombre: 'Ana', Valor: 1.5 }]);
});

test('rechaza archivos que no son hojas de cálculo', () => {
  assert.throws(() => leer('%PDF-1.7', 'datos.pdf'), /Formato no admitido/);
});

test('avisa si una hoja de cálculo está dañada', () => {
  assert.throws(() => leer('esto no es un libro', 'datos.xlsx'), /No pudimos leer/);
});
