import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { setTimeout as esperar } from 'node:timers/promises';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import PizZip from 'pizzip';
import * as XLSX from 'xlsx';

const PORT = '3999';
const URL_BASE = `http://localhost:${PORT}`;
// Carpetas temporales propias: así se puede comprobar que quedan vacías
const UPLOADS_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'documapper-subidas-'));
const DOWNLOADS_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'documapper-descargas-'));
let servidor;
let consola = '';

before(async () => {
  servidor = spawn(process.execPath, ['src/server.js'], {
    // Sin clave de ConvertAPI: las pruebas nunca llaman al servicio real
    env: { ...process.env, PORT, UPLOADS_DIR, DOWNLOADS_DIR, CONVERT_API_SECRET: '' },
    stdio: ['ignore', 'pipe', 'pipe']
  });
  servidor.stdout.on('data', parte => { consola += parte; });
  servidor.stderr.on('data', parte => { consola += parte; });
  for (let i = 0; i < 40; i++) {
    assert.equal(servidor.exitCode, null, 'El servidor se cerró al arrancar');
    try {
      if ((await fetch(`${URL_BASE}/api/health`)).ok) return;
    } catch {}
    await esperar(250);
  }
  throw new Error('El servidor no arrancó');
});

after(() => {
  servidor?.kill();
  fs.rmSync(UPLOADS_DIR, { recursive: true, force: true });
  fs.rmSync(DOWNLOADS_DIR, { recursive: true, force: true });
});

async function subirArchivo(ruta, contenido, nombre) {
  const form = new FormData();
  form.append('file', new Blob([contenido]), nombre);
  const res = await fetch(URL_BASE + ruta, { method: 'POST', body: form });
  return { status: res.status, cuerpo: await res.json() };
}

async function subir(ruta, contenido, nombre) {
  const { status, cuerpo } = await subirArchivo(ruta, contenido, nombre);
  assert.equal(status, 200, cuerpo.error);
  return cuerpo;
}

// Libro con una fecha y un valor en pesos, escrito con SheetJS en el formato pedido
function crearLibro(bookType) {
  const hoja = XLSX.utils.aoa_to_sheet([['Nombre', 'Fecha', 'Valor'], ['Ana', 45366, 850000]]);
  hoja.B2.z = 'dd/mm/yyyy'; // 45366 = 15 de marzo de 2024
  hoja.C2.z = '"$"#,##0';
  const libro = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(libro, hoja, 'Datos');
  return XLSX.write(libro, { bookType, type: 'buffer' });
}

async function enviarJson(ruta, datos) {
  const res = await fetch(URL_BASE + ruta, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(datos)
  });
  return { status: res.status, cuerpo: await res.json() };
}

async function enviar(ruta, datos) {
  const { status, cuerpo } = await enviarJson(ruta, datos);
  assert.equal(status, 200, cuerpo.error);
  return cuerpo;
}

// La plantilla viaja junto con los datos en la misma petición
async function generar(plantilla, datos) {
  const form = new FormData();
  form.append('plantilla', new Blob([plantilla]), 'plantilla.docx');
  form.append('datos', typeof datos === 'string' ? datos : JSON.stringify(datos));
  const res = await fetch(URL_BASE + '/api/mapping/generate', { method: 'POST', body: form });
  return { status: res.status, cuerpo: await res.json() };
}

const subidasPendientes = () => fs.readdirSync(UPLOADS_DIR);

function crearPlantilla() {
  const tipos = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
  const zip = new PizZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${tipos}"/></Types>`);
  zip.file('word/document.xml', '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hola {Nombre}</w:t></w:r></w:p></w:body></w:document>');
  return zip.generate({ type: 'nodebuffer' });
}

test('muestra la página principal', async () => {
  assert.equal((await fetch(URL_BASE)).status, 200);
});

let lote; // lote generado en la prueba siguiente, para las pruebas de descarga

test('genera los documentos y el ZIP', async () => {
  const libro = new ExcelJS.Workbook();
  libro.addWorksheet('Datos').addRows([['Nombre'], ['Ana'], ['Luis']]);
  const excel = await subir('/api/excel/parse', await libro.xlsx.writeBuffer(), 'datos.xlsx');
  assert.equal(excel.totalRows, 2);

  const word = await subir('/api/word/extract-variables', crearPlantilla(), 'plantilla.docx');
  assert.deepEqual(word.placeholders, ['Nombre']);

  const { status, cuerpo: generado } = await generar(crearPlantilla(), {
    mappings: { Nombre: 'Nombre' },
    excelData: excel.data,
    filenameColumn: 'Nombre',
    initialName: 'PruebaCI'
  });
  assert.equal(status, 200, generado.error);
  assert.equal(generado.totalGenerated, 2);
  lote = generado.lote;

  // Las direcciones no llevan nombres: el nombre real llega en Content-Disposition
  assert.deepEqual(generado.files.map(f => f.archivo), ['0001.docx', '0002.docx']);
  const suelto = await fetch(`${URL_BASE}/api/download/${lote}/0001.docx`);
  assert.equal(suelto.status, 200);
  assert.match(suelto.headers.get('content-disposition'), /PruebaCI_[A-Z]{3}_Ana\.docx/);

  const { downloadUrl, incluidos } = await enviar('/api/mapping/download-all-docx', { lote });
  assert.equal(incluidos, 2);
  assert.doesNotMatch(downloadUrl, /Ana|Luis/);
  const descarga = await fetch(URL_BASE + downloadUrl);
  assert.equal(descarga.status, 200);

  const zip = new PizZip(await descarga.arrayBuffer());
  const nombres = Object.keys(zip.files);
  assert.ok(nombres.some(nombre => nombre.endsWith('_Ana.docx')));
  const textos = nombres.map((nombre) =>
    new PizZip(zip.file(nombre).asUint8Array()).file('word/document.xml').asText()
  );
  assert.equal(textos.length, 2);
  assert.ok(textos.some((texto) => texto.includes('Hola Ana')));
  assert.ok(textos.some((texto) => texto.includes('Hola Luis')));
});

// ===== Fase 1: contención =====
test('no deja copias de las subidas, tampoco si la generación falla', async () => {
  assert.deepEqual(subidasPendientes(), []);
  const { status } = await generar(crearPlantilla(), 'esto no es JSON');
  assert.equal(status, 400);
  const { status: sinDatos } = await generar('no es un docx', { mappings: { Nombre: 'Nombre' }, excelData: [{ Nombre: 'Ana' }] });
  assert.equal(sinDatos, 200); // la fila falla, pero la respuesta es normal
  await subirArchivo('/api/excel/parse', 'esto no es un libro', 'datos.xlsx');
  assert.deepEqual(subidasPendientes(), []);
});

test('descargar con otro lote da 404', async () => {
  const otroLote = `${Date.now()}-00000000-0000-4000-8000-000000000000`;
  const res = await fetch(`${URL_BASE}/api/download/${otroLote}/0001.docx`);
  assert.equal(res.status, 404);
  assert.ok((await res.json()).error);
});

test('una ruta con ../ o %2F da 400', async () => {
  for (const archivo of ['..%2F..%2F.env', '%2E%2E%2Fnombres.json', 'nombres.json', '0001.docx%2F..']) {
    const res = await fetch(`${URL_BASE}/api/download/${lote}/${archivo}`);
    assert.equal(res.status, 400, archivo);
  }
  const res = await fetch(`${URL_BASE}/api/download/..%2F..%2Fsrc/server.js`);
  assert.equal(res.status, 400);
});

test('un ZIP de otro lote no incluye nada', async () => {
  const otroLote = `${Date.now()}-00000000-0000-4000-8000-000000000000`;
  const { status, cuerpo } = await enviarJson('/api/mapping/download-all-docx', { lote: otroLote, nombres: ['0001.docx'] });
  assert.equal(status, 404);
  assert.equal(cuerpo.downloadUrl, undefined);
  const invalido = await enviarJson('/api/mapping/download-all-docx', { filenames: ['../../.env'] });
  assert.equal(invalido.status, 400);
});

test('un archivo de más de 25 MB recibe un error claro, en JSON', async () => {
  const grande = new Uint8Array(26 * 1024 * 1024);
  const { status, cuerpo } = await subirArchivo('/api/word/extract-variables', grande, 'plantilla.docx');
  assert.equal(status, 413);
  assert.match(cuerpo.error, /25 MB/);
  await esperar(100);
  assert.deepEqual(subidasPendientes(), []);
});

test('sin CORS y con errores en JSON sin detalles internos', async () => {
  const res = await fetch(`${URL_BASE}/api/health`, { headers: { Origin: 'https://otro-sitio.example' } });
  assert.equal(res.headers.get('access-control-allow-origin'), null);
  const roto = await fetch(`${URL_BASE}/api/mapping/download-all-docx`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{roto'
  });
  assert.equal(roto.status, 400);
  assert.deepEqual(await roto.json(), { error: 'La petición no es válida.' });
});

test('el PDF responde en JSON si falta la clave de ConvertAPI', async () => {
  const { status, cuerpo } = await enviarJson('/api/mapping/download-all-pdf', { lote });
  assert.equal(status, 503);
  assert.ok(cuerpo.error);
});

// ===== Formatos de hoja de cálculo =====
test('lee fechas y detecta moneda en un .xlsx', async () => {
  const libro = new ExcelJS.Workbook();
  const hoja = libro.addWorksheet('Datos');
  hoja.addRows([['Nombre', 'Fecha', 'Valor'], ['Ana', new Date(Date.UTC(2024, 2, 15)), 850000]]);
  hoja.getCell('B2').numFmt = 'dd/mm/yyyy';
  hoja.getCell('C2').numFmt = '"$"#,##0';
  const excel = await subir('/api/excel/parse', await libro.xlsx.writeBuffer(), 'datos.xlsx');
  assert.deepEqual(excel.data, [{ Nombre: 'Ana', Fecha: '15/03/24', Valor: 850000 }]);
  assert.deepEqual(excel.columnFormats, { Valor: 'currency' });
});

for (const [extension, bookType] of [['.xls', 'biff8'], ['.ods', 'ods'], ['.xlsb', 'xlsb']]) {
  test(`lee un archivo ${extension}`, async () => {
    const excel = await subir('/api/excel/parse', crearLibro(bookType), `datos${extension}`);
    assert.deepEqual(excel.headers, ['Nombre', 'Fecha', 'Valor']);
    assert.deepEqual(excel.data, [{ Nombre: 'Ana', Fecha: '15/03/24', Valor: 850000 }]);
  });
}

test('lee un CSV con punto y coma, comillas y tildes', async () => {
  // Empieza con «ID;», que otros lectores confunden con el formato SYLK
  const csv = '﻿ID;Nombre;Valor;Nota\r\n1;"Pérez, Ana";1234,5;"dice ""hola"""\r\n\r\n2;Luis;850000;\r\n';
  const excel = await subir('/api/excel/parse', csv, 'datos.csv');
  assert.deepEqual(excel.headers, ['ID', 'Nombre', 'Valor', 'Nota']);
  assert.deepEqual(excel.data, [
    { ID: 1, Nombre: 'Pérez, Ana', Valor: 1234.5, Nota: 'dice "hola"' },
    { ID: 2, Nombre: 'Luis', Valor: 850000, Nota: '' }
  ]);
});

test('lee un CSV guardado en ANSI y conserva los ceros a la izquierda', async () => {
  const csv = Buffer.from('Ciudad,Código\nBogotá,0012\n', 'latin1');
  const excel = await subir('/api/excel/parse', csv, 'datos.csv');
  assert.deepEqual(excel.data, [{ Ciudad: 'Bogotá', Código: '0012' }]);
});

test('lee un TSV', async () => {
  const excel = await subir('/api/excel/parse', 'Nombre\tValor\nAna\t1.5\n', 'datos.tsv');
  assert.deepEqual(excel.data, [{ Nombre: 'Ana', Valor: 1.5 }]);
});

test('rechaza archivos que no son hojas de cálculo', async () => {
  const { status, cuerpo } = await subirArchivo('/api/excel/parse', '%PDF-1.7', 'datos.pdf');
  assert.equal(status, 400);
  assert.match(cuerpo.error, /Formato no admitido/);
});

test('avisa si una hoja de cálculo está dañada', async () => {
  const { status, cuerpo } = await subirArchivo('/api/excel/parse', 'esto no es un libro', 'datos.xlsx');
  assert.equal(status, 400);
  assert.match(cuerpo.error, /No pudimos leer/);
});

// Al final: revisa todo lo que el servidor escribió durante las pruebas
test('ningún mensaje de consola contiene datos de las filas ni nombres de archivo', async () => {
  assert.ok(consola.includes('"evento":"generar"'), 'El servidor debería registrar los eventos');
  for (const dato of ['Ana', 'Luis', 'Pérez', 'PruebaCI', 'plantilla.docx', 'datos.xlsx', '.docx']) {
    assert.ok(!consola.includes(dato), `La consola contiene «${dato}»`);
  }
});
