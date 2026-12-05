import { test } from 'node:test';
import assert from 'node:assert/strict';
import PizZip from 'pizzip';
import { leerEtiquetas } from '../../public/features/template/read-tags.js';
import { formatValue, buildFilename, cleanPrefix, formatSize } from '../../public/shared/format.js';
import { crearGenerador, generarLote } from '../../public/features/naming/generate.js';
import { crearZip, crearEntrada, crc32 } from '../../public/shared/zip.js';

const TIPOS = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';

function crearPlantilla(cuerpo = '<w:p><w:r><w:t>Hola {Nombre}</w:t></w:r></w:p>') {
  const zip = new PizZip();
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${TIPOS}"/></Types>`);
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${cuerpo}</w:body></w:document>`);
  return zip.generate({ type: 'uint8array' });
}

const texto = bytes => new PizZip(bytes).file('word/document.xml').asText().replace(/<[^>]+>/g, '');
const bytesDe = async blob => new Uint8Array(await blob.arrayBuffer());

// ===== Plantilla =====
test('encuentra las etiquetas, aunque Word las parta en varias partes', () => {
  const plantilla = crearPlantilla('<w:p><w:r><w:t>{Nom</w:t></w:r><w:r><w:t>bre} y { Cédula } y {Nombre}</w:t></w:r></w:p>');
  assert.deepEqual(leerEtiquetas(plantilla), ['Nombre', 'Cédula']);
});

test('una plantilla que no es Word no tiene etiquetas válidas', () => {
  assert.deepEqual(leerEtiquetas(new TextEncoder().encode('texto suelto')), []);
});

// ===== Formatos y nombres =====
test('da formato a moneda, miles y porcentajes al estilo colombiano', () => {
  assert.equal(formatValue(850000, 'currency'), '$ 850.000');
  assert.equal(formatValue(-1234.5, 'thousands'), '-1.234,50');
  assert.equal(formatValue(0.25, 'percentage'), '25,00%');
  assert.equal(formatValue(1234.5, 'raw'), '1234.5');
  assert.equal(formatValue('', 'currency'), '');
  assert.equal(formatValue('sin número', 'currency'), 'sin número');
});

test('arma el nombre del archivo como PREFIJO_MES_valor.docx', () => {
  const fila = { Nombre: 'Ana María Pérez/López', Id: 7 };
  assert.equal(buildFilename(fila, 0, { column: 'Nombre', prefix: 'Informe', month: 'DIC' }), 'Informe_DIC_Ana_María_PérezLópez.docx');
  assert.equal(buildFilename({ Nombre: '' }, 2, { column: 'Nombre', prefix: '', month: 'ENE' }), 'ENE_doc_3.docx');
  // Prefijo y mes opcionales: si están vacíos, el nombre queda solo con el valor
  assert.equal(buildFilename(fila, 0, { column: 'Nombre', prefix: '', month: '' }), 'Ana_María_PérezLópez.docx');
  assert.equal(buildFilename(fila, 0, { column: 'Nombre', prefix: 'Informe', month: '' }), 'Informe_Ana_María_PérezLópez.docx');
  assert.equal(cleanPrefix(' ../Mi:prefijo* '), 'Miprefijo');
});

test('muestra el tamaño de un archivo en B, KB o MB con coma decimal', () => {
  assert.equal(formatSize(850), '850 B');
  assert.equal(formatSize(9626), '9,4 KB');
  assert.equal(formatSize(10240), '10 KB');
  assert.equal(formatSize(18900), '18 KB');
  assert.equal(formatSize(1258291), '1,2 MB');
  assert.equal(formatSize(2048), '2 KB');
});

// ===== Generación =====
test('rellena el documento con los datos y los formatos', () => {
  const generar = crearGenerador(crearPlantilla('<w:p><w:r><w:t>Hola {Nombre}, valor {Valor}</w:t></w:r></w:p>'), {
    mappings: { Nombre: 'Nombre', Valor: 'Monto' },
    formats: { Valor: 'currency' }
  });
  const { bytes, usedFallback } = generar({ Nombre: 'Ana', Monto: 850000 });
  assert.equal(usedFallback, false);
  assert.equal(texto(bytes), 'Hola Ana, valor $ 850.000');
});

test('si docxtemplater falla, usa el método alternativo', () => {
  // Una llave sin cerrar hace fallar a docxtemplater
  const generar = crearGenerador(crearPlantilla('<w:p><w:r><w:t>Hola {Nombre} {roto y {Otra}</w:t></w:r></w:p>'), {
    mappings: { Nombre: 'Nombre' }
  });
  const { bytes, usedFallback } = generar({ Nombre: 'Ana $&' });
  assert.equal(usedFallback, true);
  assert.equal(texto(bytes), 'Hola Ana $& {roto y ');
});

test('genera un lote: un documento por fila, y los nombres repetidos se reemplazan', async () => {
  const avance = [];
  const { files, failed } = await generarLote(crearPlantilla(), [{ Nombre: 'Ana' }, { Nombre: 'Luis' }, { Nombre: 'ana' }], {
    mappings: { Nombre: 'Nombre' }, column: 'Nombre', prefix: 'Prueba', month: 'DIC'
  }, (hechos, total) => avance.push(`${hechos}/${total}`));
  assert.deepEqual(avance, ['1/3', '2/3', '3/3']);
  assert.deepEqual(failed, []);
  assert.deepEqual(files.map(f => f.nombre), ['Prueba_DIC_ana.docx', 'Prueba_DIC_Luis.docx']);
  assert.equal(texto(await bytesDe(files[0].blob)), 'Hola ana');
});

test('una plantilla dañada marca las filas que fallaron', async () => {
  const { files, failed } = await generarLote(new TextEncoder().encode('no es un docx'), [{ Nombre: 'Ana' }], {
    mappings: { Nombre: 'Nombre' }
  });
  assert.deepEqual(files, []);
  assert.deepEqual(failed, [1]);
});

// ===== ZIP =====
test('el ZIP se abre, conserva los nombres con tildes y los datos', async () => {
  const contenido = new TextEncoder().encode('contenido de prueba');
  assert.equal(crc32(new TextEncoder().encode('123456789')), 0xcbf43926);
  const zip = crearZip([crearEntrada('Informe_DIC_José.docx', contenido), crearEntrada('otro.txt', new Uint8Array())]);
  const leido = new PizZip(await bytesDe(zip));
  assert.deepEqual(Object.keys(leido.files), ['Informe_DIC_José.docx', 'otro.txt']);
  assert.equal(leido.file('Informe_DIC_José.docx').asText(), 'contenido de prueba');
});
