// Fase 4: cabeceras de seguridad y ningún recurso de terceros
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { setTimeout as esperar } from 'node:timers/promises';
import { hashesDeScriptsEnLinea } from '../../src/middlewares/security-headers.js';

const PORT = '3995';
const URL_BASE = `http://localhost:${PORT}`;
let servidor;

before(async () => {
  servidor = spawn(process.execPath, ['src/server.js'], {
    env: { ...process.env, PORT, CONVERT_API_SECRET: '' },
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

const CABECERAS = {
  'referrer-policy': 'no-referrer',
  'x-content-type-options': 'nosniff',
  'x-frame-options': 'DENY',
  'cross-origin-opener-policy': 'same-origin'
};

test('la página, sus archivos y la API llevan las cabeceras de seguridad', async () => {
  for (const ruta of ['/', '/main.js', '/vendor/fonts/fonts.css', '/api/health', '/api/no-existe']) {
    const res = await fetch(URL_BASE + ruta);
    for (const [nombre, valor] of Object.entries(CABECERAS)) {
      assert.equal(res.headers.get(nombre), valor, `${ruta}: ${nombre}`);
    }
    assert.match(res.headers.get('strict-transport-security'), /max-age=\d+/, ruta);
    assert.match(res.headers.get('permissions-policy'), /camera=\(\)/, ruta);
    assert.equal(res.headers.get('x-powered-by'), null, ruta);
    assert.match(res.headers.get('content-security-policy'), /default-src 'self'/, ruta);
  }
});

test('la API no se guarda en caché', async () => {
  assert.equal((await fetch(`${URL_BASE}/api/health`)).headers.get('cache-control'), 'no-store');
  const pdf = await fetch(`${URL_BASE}/api/pdf`, { method: 'POST' });
  assert.equal(pdf.headers.get('cache-control'), 'no-store');
});

test('la CSP solo permite el propio dominio y no se puede mostrar dentro de otro sitio', async () => {
  const csp = (await fetch(URL_BASE)).headers.get('content-security-policy');
  const directivas = Object.fromEntries(csp.split('; ').map(d => [d.split(' ')[0], d.split(' ').slice(1)]));
  assert.deepEqual(directivas['connect-src'], ["'self'"]);
  assert.deepEqual(directivas['frame-ancestors'], ["'none'"]);
  assert.deepEqual(directivas['object-src'], ["'none'"]);
  for (const [directiva, fuentes] of Object.entries(directivas)) {
    assert.ok(!fuentes.some(f => /^https?:|\*/.test(f)), `${directiva} permite otro dominio`);
    if (directiva === 'script-src') assert.ok(!fuentes.includes("'unsafe-inline'") && !fuentes.includes("'unsafe-eval'"));
  }
});

test('la CSP permite el mapa de importación de la página por su hash', async () => {
  const html = await (await fetch(URL_BASE)).text();
  const csp = (await fetch(URL_BASE)).headers.get('content-security-policy');
  const hashes = hashesDeScriptsEnLinea(html);
  assert.ok(hashes.length >= 1);
  for (const hash of hashes) assert.ok(csp.includes(hash), hash);
});

test('la página no carga nada de otros dominios', async () => {
  const html = await (await fetch(URL_BASE)).text();
  const recursos = [...html.matchAll(/<(?:script|link)\b[^>]*\b(?:src|href)="([^"]+)"/g)]
    .filter(([etiqueta]) => !/rel="canonical"/.test(etiqueta))
    .map(m => m[1]);
  assert.ok(recursos.length > 0);
  for (const recurso of recursos) assert.ok(!/^(https?:)?\/\//.test(recurso), recurso);
  // Ni el código propio ni los estilos piden CDN o Google Fonts
  const propios = fs.readdirSync('public', { recursive: true })
    .filter(ruta => /\.(js|css|html)$/.test(ruta) && !ruta.startsWith('vendor'));
  for (const ruta of propios) {
    const codigo = fs.readFileSync(path.join('public', ruta), 'utf8');
    assert.ok(!/cdn\.jsdelivr\.net|fonts\.googleapis\.com|fonts\.gstatic\.com|unpkg\.com/.test(codigo), ruta);
  }
});

test('los enlaces externos no envían la página de origen', async () => {
  const html = await (await fetch(URL_BASE)).text();
  const externos = [...html.matchAll(/<a\b[^>]*href="https?:[^"]*"[^>]*>/g)].map(m => m[0]);
  assert.ok(externos.length > 0);
  for (const enlace of externos) assert.match(enlace, /rel="noopener noreferrer"/, enlace);
});

test('sirve las fuentes, los íconos y la vista previa desde public/vendor', async () => {
  const css = await (await fetch(`${URL_BASE}/vendor/fonts/fonts.css`)).text();
  const fuentes = [...css.matchAll(/url\(\.\/([^)]+)\)/g)].map(m => m[1]);
  assert.equal(fuentes.length, 6);
  const archivos = [
    ...fuentes.map(f => `vendor/fonts/${f}`),
    'vendor/bootstrap-icons/fonts/bootstrap-icons.woff2',
    'vendor/preview/jszip.min.js',
    'vendor/preview/docx-preview.min.js'
  ];
  for (const archivo of archivos) assert.equal((await fetch(`${URL_BASE}/${archivo}`)).status, 200, archivo);
});
