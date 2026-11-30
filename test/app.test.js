import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { setTimeout as esperar } from 'node:timers/promises';
import ExcelJS from 'exceljs';
import PizZip from 'pizzip';

const PORT = '3999';
const URL_BASE = `http://localhost:${PORT}`;
let servidor;

before(async () => {
  servidor = spawn(process.execPath, ['src/server.js'], {
    env: { ...process.env, PORT },
    stdio: 'ignore'
  });
  for (let i = 0; i < 40; i++) {
    assert.equal(servidor.exitCode, null, 'El servidor se cerró al arrancar');
    try {
      if ((await fetch(`${URL_BASE}/api/health`)).ok) return;
    } catch {}
    await esperar(250);
  }
  throw new Error('El servidor no arrancó');
});

after(() => servidor?.kill());

async function subir(ruta, contenido, nombre) {
  const form = new FormData();
  form.append('file', new Blob([contenido]), nombre);
  const res = await fetch(URL_BASE + ruta, { method: 'POST', body: form });
  assert.equal(res.status, 200);
  return res.json();
}

async function enviar(ruta, datos) {
  const res = await fetch(URL_BASE + ruta, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(datos)
  });
  assert.equal(res.status, 200);
  return res.json();
}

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

test('genera los documentos y el ZIP', async () => {
  const libro = new ExcelJS.Workbook();
  libro.addWorksheet('Datos').addRows([['Nombre'], ['Ana'], ['Luis']]);
  const excel = await subir('/api/excel/parse', await libro.xlsx.writeBuffer(), 'datos.xlsx');
  assert.equal(excel.totalRows, 2);

  const word = await subir('/api/word/extract-variables', crearPlantilla(), 'plantilla.docx');
  assert.deepEqual(word.placeholders, ['Nombre']);

  const generado = await enviar('/api/mapping/generate', {
    templateId: word.templateId,
    mappings: { Nombre: 'Nombre' },
    excelData: excel.data,
    filenameColumn: 'Nombre',
    initialName: 'PruebaCI'
  });
  assert.equal(generado.totalGenerated, 2);

  const { downloadUrl } = await enviar('/api/mapping/download-all-docx', {
    filenames: generado.allFilenames
  });
  const descarga = await fetch(URL_BASE + downloadUrl);
  assert.equal(descarga.status, 200);

  const zip = new PizZip(await descarga.arrayBuffer());
  const textos = Object.keys(zip.files).map((nombre) =>
    new PizZip(zip.file(nombre).asUint8Array()).file('word/document.xml').asText()
  );
  assert.equal(textos.length, 2);
  assert.ok(textos.some((texto) => texto.includes('Hola Ana')));
  assert.ok(textos.some((texto) => texto.includes('Hola Luis')));
});
