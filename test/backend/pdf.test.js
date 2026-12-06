// Fase 3: conversión a PDF contra un ConvertAPI falso local. Nunca se llama al servicio real.
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import http from 'node:http';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { setTimeout as esperar } from 'node:timers/promises';
import PizZip from 'pizzip';
import { POLITICA_VERSION } from '../../public/shared/consent.js';

const PORT = '3998';
const URL_BASE = `http://localhost:${PORT}`;
const SECRETO = 'secreto-de-prueba-123';
const PDF_FALSO = '%PDF-1.7 documento falso';

let convertApiFalso;
let servidor;
let consola = '';
const recibidas = []; // peticiones que llegaron al ConvertAPI falso

before(async () => {
  // Responde como ConvertAPI con Accept: application/octet-stream. Si el documento dice FALLAR, responde un error;
  // si dice SIN_CONVERSIONES o CLAVE_MALA, responde como una cuenta agotada o una clave que no sirve.
  convertApiFalso = http.createServer((req, res) => {
    const partes = [];
    req.on('data', parte => partes.push(parte));
    req.on('end', () => {
      const cuerpo = Buffer.concat(partes);
      recibidas.push({ metodo: req.method, url: req.url, cabeceras: req.headers, cuerpo: cuerpo.toString('latin1') });
      const error = cuerpo.includes('FALLAR') ? [500, 5001, 'Conversion failed.']
        : cuerpo.includes('SIN_CONVERSIONES') ? [403, 4030, 'No conversions remaining.']
        : cuerpo.includes('CLAVE_MALA') ? [401, 4011, 'Invalid credentials.']
        : null;
      if (error) {
        const [estado, Code, Message] = error;
        res.writeHead(estado, { 'Content-Type': 'application/json' });
        return res.end(JSON.stringify({ Code, Message }));
      }
      res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Disposition': 'attachment; filename="documento.pdf"' });
      res.end(PDF_FALSO);
    });
  });
  await new Promise(resolve => convertApiFalso.listen(0, resolve));

  servidor = spawn(process.execPath, ['src/server.js'], {
    env: {
      ...process.env, PORT,
      CONVERT_API_SECRET: SECRETO,
      CONVERT_API_URL: `http://localhost:${convertApiFalso.address().port}/`
    },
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
  convertApiFalso?.close();
});

function crearDocx(texto) {
  const zip = new PizZip();
  zip.file('word/document.xml', `<w:document><w:body><w:p><w:r><w:t>${texto}</w:t></w:r></w:p></w:body></w:document>`);
  return zip.generate({ type: 'uint8array' });
}

// Aunque el navegador mandara el nombre real, a ConvertAPI debe llegar un nombre neutro
async function pedirPdf(texto, nombre = 'Informe_DIC_Ana_Perez.docx', version = POLITICA_VERSION) {
  const form = new FormData();
  form.append('documento', new Blob([crearDocx(texto)]), nombre);
  const headers = version ? { 'X-Politica-Version': version } : {};
  return fetch(`${URL_BASE}/api/pdf`, { method: 'POST', body: form, headers });
}

const temporales = () => fs.readdirSync(os.tmpdir()).filter(nombre => nombre.startsWith('documapper-'));

test('convierte con la API directa, sin guardar el archivo y sin nombres reales', async () => {
  const antes = temporales();
  const res = await pedirPdf('Hola Ana');
  assert.equal(res.status, 200);
  assert.equal(res.headers.get('content-type'), 'application/pdf');
  assert.equal(Buffer.from(await res.arrayBuffer()).toString(), PDF_FALSO);

  const [peticion] = recibidas;
  assert.equal(peticion.metodo, 'POST');
  assert.equal(peticion.url, '/convert/docx/to/pdf');
  assert.equal(peticion.cabeceras.authorization, `Bearer ${SECRETO}`);
  assert.equal(peticion.cabeceras.accept, 'application/octet-stream');
  assert.match(peticion.cuerpo, /name="StoreFile"\r\n\r\nfalse\r\n/);
  assert.match(peticion.cuerpo, /name="File"; filename="documento\.docx"/);
  assert.ok(!peticion.cuerpo.includes('Ana_Perez'), 'El nombre real llegó a ConvertAPI');
  assert.deepEqual(temporales(), antes, 'El servidor dejó archivos temporales');
});

test('sin la aceptación vigente del aviso de privacidad responde 403 y no envía nada', async () => {
  const antes = recibidas.length;
  for (const version of [null, '2000-01-01']) {
    const res = await pedirPdf('Hola Ana', undefined, version);
    assert.equal(res.status, 403, String(version));
    assert.match((await res.json()).error, /aviso de privacidad/);
  }
  assert.equal(recibidas.length, antes, 'Llegó una petición a ConvertAPI sin aceptación');
});

test('si ConvertAPI falla, responde un error claro en JSON y no deja rastros', async () => {
  const antes = temporales();
  const res = await pedirPdf('FALLAR');
  assert.equal(res.status, 502);
  assert.deepEqual(Object.keys(await res.json()), ['error']);
  assert.deepEqual(temporales(), antes);
  await esperar(100);
  assert.match(consola, /"tipo":"CONVERTAPI_5001"/);
});

test('si la cuenta no tiene conversiones o la clave no sirve, responde 503 sin pedir que se reintente', async () => {
  for (const [texto, codigo] of [['SIN_CONVERSIONES', 4030], ['CLAVE_MALA', 4011]]) {
    const res = await pedirPdf(texto);
    assert.equal(res.status, 503, texto);
    const { error } = await res.json();
    assert.equal(error, 'La conversión a PDF no está disponible en este momento.');
    await esperar(100);
    assert.match(consola, new RegExp(`"tipo":"CONVERTAPI_${codigo}"`));
  }
});

test('la clave de ConvertAPI nunca llega al navegador', async () => {
  // Ni en la página, ni en las respuestas, ni en la URL de la petición a ConvertAPI
  const pagina = await (await fetch(URL_BASE)).text();
  assert.ok(!pagina.includes(SECRETO));
  assert.equal((await fetch(`${URL_BASE}/.env`)).status, 404);
  const res = await pedirPdf('Hola');
  assert.ok(![...res.headers.values()].some(valor => valor.includes(SECRETO)));
  assert.ok(recibidas.every(p => !p.url.includes(SECRETO)));
  // El código del navegador no menciona la clave ni llama a ConvertAPI directamente
  const archivos = fs.readdirSync('public', { recursive: true })
    .filter(ruta => ruta.endsWith('.js') && !ruta.startsWith('vendor'));
  for (const ruta of archivos) {
    const codigo = fs.readFileSync(path.join('public', ruta), 'utf8');
    assert.ok(!/CONVERT_API|v2\.convertapi\.com/.test(codigo), ruta);
  }
});

// Al final: revisa todo lo que el servidor escribió durante las pruebas
test('los registros no llevan datos, nombres de archivo ni la clave', () => {
  assert.ok(consola.includes('"evento":"pdf"'));
  for (const dato of ['Ana', 'Informe', '.docx', SECRETO]) {
    assert.ok(!consola.includes(dato), `La consola contiene «${dato}»`);
  }
});
