import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { setTimeout as esperar } from 'node:timers/promises';
import fs from 'node:fs';
import os from 'node:os';
import PizZip from 'pizzip';
import { POLITICA_VERSION } from '../../public/shared/consent.js';

const ACEPTACION = { 'X-Politica-Version': POLITICA_VERSION };

const PORT = '3999';
const URL_BASE = `http://localhost:${PORT}`;
let servidor;
let consola = '';

before(async () => {
  servidor = spawn(process.execPath, ['src/server.js'], {
    // Sin clave de ConvertAPI: las pruebas nunca llaman al servicio real
    env: { ...process.env, PORT, CONVERT_API_SECRET: '' },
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

after(() => servidor?.kill());

function crearDocx() {
  const zip = new PizZip();
  zip.file('word/document.xml', '<w:document><w:body><w:p><w:r><w:t>Hola Ana</w:t></w:r></w:p></w:body></w:document>');
  return zip.generate({ type: 'uint8array' });
}

async function pedirPdf(contenido, nombre = 'documento.docx') {
  const form = new FormData();
  form.append('documento', new Blob([contenido]), nombre);
  const res = await fetch(`${URL_BASE}/api/pdf`, { method: 'POST', body: form, headers: ACEPTACION });
  return { status: res.status, cuerpo: await res.json() };
}

const archivosTemporalesPdf = () => fs.readdirSync(os.tmpdir()).filter(nombre => nombre.startsWith('documapper-pdf-'));

test('muestra la página principal', async () => {
  const res = await fetch(URL_BASE);
  assert.equal(res.status, 200);
  const html = await res.text();
  assert.match(html, /<script type="module" src="main.js">/);
});

test('sirve las librerías del navegador desde el propio dominio, como JavaScript', async () => {
  const archivos = [
    'vendor/xlsx.mjs', 'vendor/pizzip.mjs', 'vendor/docxtemplater.mjs',
    'features/data/read-sheet.js', 'features/naming/generate.js', 'features/template/read-tags.js',
    'shared/format.js', 'shared/zip.js'
  ];
  for (const archivo of archivos) {
    const res = await fetch(new URL(`/${archivo}`, URL_BASE));
    assert.equal(res.status, 200, archivo);
    assert.match(res.headers.get('content-type'), /javascript/, archivo);
  }
});

test('existe cada estilo y script que pide la página', async () => {
  const html = await (await fetch(URL_BASE)).text();
  const estilos = [...html.matchAll(/<link rel="stylesheet" href="([^"]+)"/g)].map(m => m[1]).filter(ruta => !/^https?:/.test(ruta));
  const scripts = [...html.matchAll(/<script[^>]* src="([^"]+)"/g)].map(m => m[1]).filter(ruta => !/^https?:/.test(ruta));
  assert.ok(estilos.length > 0 && scripts.length > 0);
  for (const [rutas, tipo] of [[estilos, /css/], [scripts, /javascript/]]) {
    for (const ruta of rutas) {
      const res = await fetch(new URL(`/${ruta}`, URL_BASE));
      assert.equal(res.status, 200, ruta);
      assert.match(res.headers.get('content-type'), tipo, ruta);
    }
  }
});

test('las librerías de public/vendor corresponden a las versiones instaladas', () => {
  // Si falla, ejecuta `pnpm run vendor`
  const copiadas = JSON.parse(fs.readFileSync('public/vendor/versiones.json', 'utf8'));
  for (const [paquete, version] of Object.entries(copiadas)) {
    const instalada = JSON.parse(fs.readFileSync(`node_modules/${paquete}/package.json`, 'utf8')).version;
    assert.equal(version, instalada, paquete);
  }
});

test('el servidor ya no recibe hojas de cálculo, plantillas ni documentos', async () => {
  for (const ruta of ['/api/excel/parse', '/api/word/extract-variables', '/api/mapping/generate', '/api/mapping/download-all-docx', '/api/mapping/download-all-pdf']) {
    const res = await fetch(URL_BASE + ruta, { method: 'POST' });
    assert.equal(res.status, 404, ruta);
  }
  assert.equal((await fetch(`${URL_BASE}/api/download/x/0001.docx`)).status, 404);
});

test('el PDF responde en JSON si falta la clave de ConvertAPI', async () => {
  const { status, cuerpo } = await pedirPdf(crearDocx());
  assert.equal(status, 503);
  assert.match(cuerpo.error, /PDF/);
});

test('un archivo de más de 25 MB recibe un error claro, en JSON', async () => {
  const { status, cuerpo } = await pedirPdf(new Uint8Array(26 * 1024 * 1024));
  assert.equal(status, 413);
  assert.match(cuerpo.error, /25 MB/);
});

test('sin CORS y con errores en JSON sin detalles internos', async () => {
  const res = await fetch(`${URL_BASE}/api/health`, { headers: { Origin: 'https://otro-sitio.example' } });
  assert.equal(res.headers.get('access-control-allow-origin'), null);
  const form = new FormData();
  form.append('otro', new Blob(['x']), 'x.docx');
  const raro = await fetch(`${URL_BASE}/api/pdf`, { method: 'POST', body: form, headers: ACEPTACION });
  assert.ok([400, 503].includes(raro.status));
  assert.deepEqual(Object.keys(await raro.json()), ['error']);
});

test('no deja archivos temporales del PDF', () => {
  assert.deepEqual(archivosTemporalesPdf(), []);
});

// Al final: revisa todo lo que el servidor escribió durante las pruebas
test('ningún mensaje de consola contiene datos ni nombres de archivo', () => {
  for (const dato of ['Ana', 'documento.docx', '.docx']) {
    assert.ok(!consola.includes(dato), `La consola contiene «${dato}»`);
  }
});
